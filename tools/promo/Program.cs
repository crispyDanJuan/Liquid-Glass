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

        private const string DefaultFlac =
            @"C:\Users\Dai\.gemini\antigravity\brain\ef1858b0-2cb2-4f1b-a57c-134ca47d2e53\.user_uploaded\uploaded_media_1796642532381.flac";

        private static readonly double[] SceneStarts = { 0.0, 3.5, 7.0, 10.5, 14.0, 21.0, 27.5, 34.5, 41.5 };
        private static readonly double[] KeyframeTimes = {
            1.8, 5.2, 8.8, 12.8,
            18.2, 21.8, 24.5, 28.4,
            31.5, 36.8, 40.3, 44.5
        };

        // 共享原生 Ribbon 按钮坐标，确保鼠标点击严丝合缝
        private static readonly float[] RibbonBtnXs = { 160f, 250f, 340f, 455f, 575f, 675f, 805f, 905f };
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

            string flacPath = args.Length > 0 && File.Exists(args[0]) ? args[0] : DefaultFlac;
            if (!File.Exists(flacPath))
            {
                Console.Error.WriteLine("Audio file not found: " + flacPath);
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

            Console.WriteLine("Decoding audio: " + flacPath);
            var audio = AudioMf.DecodeAudio(flacPath, FPS);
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

            string mp4Path = Path.Combine(_outDir, "LiquidGlass_v5_Promo.mp4");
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

                        double fadeWin = sc == 7 ? 0.14 : 0.26;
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
                        else if (t > _totalDur - 0.8)
                            ApplyGlobalBrightness(frameBmp, (float)EaseOutCubic((_totalDur - t) / 0.8));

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
                string montagePath = Path.Combine(_outDir, "promo_v3_montage.png");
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
                case 2: RenderScene3DragAndCopy(u, punch, sess, dst); break;
                case 3: RenderScene4ParamPanel(u, energy, punch, sess, dst); break;
                case 4: RenderScene5NineMaterials(u, energy, punch, sess, bg5, dst); break;
                case 5: RenderScene6AnimChoreo(u, energy, punch, sess, bg6, dst); break;
                case 6: RenderScene7TransitionMorph(u, energy, punch, sess, dst); break;
                case 7: RenderScene8RhythmCuts(u, globalT, energy, punch, sess, dst); break;
                default: RenderScene9Finale(u, energy, punch, sess, bg9, dst); break;
            }
        }

        /* ================================================================
           Scene 1 (0.0 - 3.5s): Kinetic Opener
           ================================================================ */
        private static void RenderScene1Opener(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);
            double e = EaseAppleMorph(u);
            double cx = 250.0 + (1670.0 - 250.0) * e;
            double cy = H / 2.0 - 20.0 + Math.Sin(u * Math.PI * 2.0) * 16.0;
            double d = 380.0 + punch * 26.0;

            var card = StandardGlass(cx, cy, d, d, d * 0.5, 2.0, 1, -80.0 + u * 160.0);
            card["mag"] = 0.055 + punch * 0.03;
            card["bezel"] = 26.0;
            card["thickness"] = 60.0;
            card["dispersion"] = 0.28 + punch * 0.20;
            card["spec"] = 1.35 + energy * 0.45;
            card["opacity"] = SmoothStep(0.0, 0.08, u);

            CopyPixelsToBitmap(sess.RenderOpaqueFrame(card), dst);

            using (var g = CreateGraphics(dst))
            {
                double a = SmoothStep(0.10, 0.35, u);
                DrawText(g, "PowerPoint，从此通透。", _ffMed, 38f, Color.FromArgb((int)(a * 195), 72, 76, 84),
                    W / 2f, H / 2f + 178f, StringAlignment.Center);
            }
        }

        /* ================================================================
           Scene 2 (3.5 - 7.0s): Native PPT UI — Click 「应用玻璃」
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

                // 顶部右对齐 Apple 标语（不遮挡按钮）
                DrawTitlePill(g, "一点，就通透。", 1440f, 152f);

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
           Scene 3 (7.0 - 10.5s): Drag & Copy — AI Makers Showcase
           ================================================================ */
        private static void RenderScene3DragAndCopy(double u, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (_photoBg != null) g.DrawImage(_photoBg, 0, 0, W, H);
                    using (var br = new SolidBrush(Color.FromArgb(46, 0, 0, 0)))
                        g.FillRectangle(br, 0, 0, W, H);

                    // 右侧替换为开发使用过的 AI 名字
                    using (var b2 = new SolidBrush(Color.FromArgb(228, 10, 118, 255)))
                        FillRoundedRect(g, b2, 1110f, 185f, 650f, 710f, 52f);
                    DrawText(g, "Gemini 4", _ffSemi, 116f, Color.White, 1435f, 445f, StringAlignment.Center);
                    DrawText(g, "DeepSeek V4.1", _ffMed, 48f, Color.FromArgb(235, 225, 240, 255), 1435f, 575f, StringAlignment.Center);
                    DrawText(g, "Kimi K3.1 Pro", _ffMed, 48f, Color.FromArgb(235, 225, 240, 255), 1435f, 650f, StringAlignment.Center);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            double dragT = EaseInOutCubic(Clamp01(u / 0.45));
            double x1 = Lerp(440, 730, dragT);
            double y1 = Lerp(580, 500, dragT);
            var c1 = StandardGlass(x1, y1, 530, 320, 56, 4.0, 0, -55 + u * 40);
            c1["bezel"] = 24.0; c1["spec"] = 1.35;

            var list = new List<Dictionary<string, object>> { c1 };
            bool pasted = u >= 0.50;
            double pop = pasted ? SpringOut(Clamp01((u - 0.50) / 0.30)) : 0.0;
            double x2 = Lerp(x1 + 30, 1390, EaseOutExpo(Clamp01((u - 0.52) / 0.35)));
            double y2 = Lerp(y1 + 30, 560, EaseOutExpo(Clamp01((u - 0.52) / 0.35)));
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

                if (u < 0.48)
                    DrawCursor(g, (float)x1 + 115f, (float)y1 + 65f, u > 0.05 && u < 0.44);
                else
                    DrawCursor(g, (float)x2 + 115f, (float)y2 + 65f, false);

                if (u >= 0.46 && u <= 0.78)
                {
                    double ka = 1.0 - Math.Abs(u - 0.62) / 0.16;
                    DrawKeycapPill(g, "Ctrl + C   →   Ctrl + V", W / 2f, 965f, Clamp01(ka));
                }
            }
        }

        /* ================================================================
           Scene 4 (10.5 - 14.0s): Native Parameter Panel — Fixed Cursor Alignment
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

            var hero = StandardGlass(720.0, 565.0, 790.0, 445.0, 64.0, 4.0, 0, -55 + u * 80);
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

                DrawText(g, "所调，即所见。", _ffSemi, 62f, Color.White, 720f, 540f, StringAlignment.Center);
                string stat = string.Format("模糊 {0:0}  ·  色散 {1:0.00}  ·  着色 {2:0}%", blurVal, dispVal, tintAmt * 100);
                DrawText(g, stat, _ffMed, 30f, Color.FromArgb(230, 238, 245, 255), 720f, 620f, StringAlignment.Center);

                // 面板精确几何常量（与滑块/色板严丝合缝）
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

                // 精确锁定鼠标到当前交互控件上（不再乱飞！）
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
           Scene 5 (14.0 - 21.0s): ALL 9 MATERIALS High-Contrast Bento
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
            double sweepIdx = (u - 0.42) / 0.52 * 8.0;

            for (int i = 0; i < 9; i++)
            {
                int col = i % 3;
                int row = i / 3;
                double appear = SpringOut(Clamp01((u - i * 0.042) / 0.22));
                double w = (i == 4) ? 430.0 : 475.0;
                double h = (i == 4) ? 150.0 : 210.0;
                double r = (i == 4) ? 75.0 : 38.0;
                double corner = (i == 4) ? 2.0 : 4.0;

                double cx = 420.0 + col * 540.0;
                double cy = 340.0 + row * 265.0 + (1.0 - appear) * 55.0;
                double focusBoost = u > 0.42 ? Math.Max(0.0, 1.0 - Math.Abs(sweepIdx - i) * 0.7) : 0.0;
                double sc = (0.86 + 0.14 * appear) * (1.0 + focusBoost * 0.045 + punch * 0.015);
                cxs[i] = cx; cys[i] = cy;

                var c = PresetCard(names[i], cx, cy, w * sc, h * sc, r * sc, corner, -60.0 + u * 120.0 + i * 18.0);
                c["spec"] = Convert.ToDouble(c["spec"]) * (1.0 + focusBoost * 0.45 + energy * 0.15);
                c["opacity"] = SmoothStep(0.0, 0.14, u - i * 0.042);
                cards.Add(c);
            }

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(cards), dst);

            using (var g = CreateGraphics(dst))
            {
                double hA = SmoothStep(0.0, 0.14, u);
                DrawText(g, "九种材质，一眼心动。", _ffSemi, 74f, Color.FromArgb((int)(hA * 250), 255, 255, 255),
                    W / 2f, 125f, StringAlignment.Center);

                // 高对比度半透深色胶囊铭牌 + 36px 纯白 Semibold，彻底解决「液态金属」等看不清问题
                for (int i = 0; i < 9; i++)
                {
                    double ta = SmoothStep(0.04, 0.22, u - i * 0.042);
                    if (ta < 0.02) continue;
                    float px = (float)cxs[i], py = (float)cys[i];
                    using (var pbr = new SolidBrush(Color.FromArgb((int)(ta * 172), 10, 12, 20)))
                        FillRoundedRect(g, pbr, px - 108f, py - 30f, 216f, 60f, 30f);
                    using (var ppen = new Pen(Color.FromArgb((int)(ta * 95), 255, 255, 255), 1.5f))
                        DrawRoundedRectPath(g, ppen, px - 108f, py - 30f, 216f, 60f, 30f);
                    DrawText(g, names[i], _ffSemi, 34f, Color.FromArgb((int)(ta * 255), 255, 255, 255),
                        px, py, StringAlignment.Center);
                }
            }
        }

        /* ================================================================
           Scene 6 (21.0 - 27.5s): Native UI Click 「录制动画」 → 4 Distinct FX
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
                        // 底图放纯净几何视觉元素（绝不放重复文字！）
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

            // 22.8 - 27.5s: 4 种完全不同的材质 + 4 种完全不同的动画特效
            double k = (u - 0.28) / 0.72;
            sess.SetBackground(bg);

            double bounce1 = SpringOut(Clamp01(k / 0.35));
            double pop2 = EaseOutExpo(Clamp01((k - 0.06) / 0.30));
            double path3 = EaseAppleMorph(Clamp01((k - 0.10) / 0.80));
            double zoom4 = EaseOutExpo(Clamp01((k - 0.14) / 0.40));

            // 1. 标准玻璃（弹跳进入 + 水平滑行）
            var c1 = PresetCard("标准玻璃", 360 + k * 270, 440 + (1.0 - bounce1) * 160, 340, 230, 48, 4.0, -50 + k * 80);
            c1["opacity"] = Clamp01(bounce1 * 1.5);

            // 2. 水晶高透（原位陀螺旋 + 节拍脉冲放大）
            double pulse2 = 1.0 + punch * 0.09 + Math.Sin(k * Math.PI * 3.0) * 0.05;
            var c2 = PresetCard("水晶高透", 940, 560, 320 * pulse2, 320 * pulse2, 160, 2.0, -45 + k * 180);
            c2["rot"] = k * Math.PI * 0.85;
            c2["opacity"] = pop2;

            // 3. 烟熏深色胶囊（S 形动作路径横扫）
            double sx3 = Lerp(1540, 1120, path3);
            double sy3 = 380 + Math.Sin(path3 * Math.PI * 2.0) * 110.0;
            var c3 = PresetCard("烟熏深色", sx3, sy3, 390, 136, 68, 2.0, -60 + k * 90);
            c3["rot"] = Math.Cos(path3 * Math.PI * 2.0) * 0.20;
            c3["opacity"] = SmoothStep(0.06, 0.20, k);

            // 4. 冰晶三角形（缩放浮起 + 倾角）
            double sc4 = 0.65 + 0.45 * zoom4;
            var c4 = PresetCard("冰晶", 1420, 745 - zoom4 * 45, 280 * sc4, 250 * sc4, 24, 2.0, -35 + k * 90);
            c4["shape"] = 2.0;
            c4["rot"] = (-12 + k * 24) * Math.PI / 180.0;
            c4["opacity"] = zoom4;

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(new List<Dictionary<string, object>> { c1, c2, c3, c4 }), dst);

            using (var g = CreateGraphics(dst))
            {
                double ta = SmoothStep(0.0, 0.16, k);
                DrawText(g, "动起来，光影也跟着动。", _ffSemi, 72f, Color.FromArgb((int)(ta * 245), 29, 29, 31),
                    W / 2f, 125f, StringAlignment.Center);
            }
        }

        /* ================================================================
           Scene 7 (27.5 - 34.5s): Native UI Click 「页面切换」 → Push & Morph
           ================================================================ */
        private static void RenderScene7TransitionMorph(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u < 0.24)
            {
                double sub = u / 0.24;
                double press = (sub >= 0.45 && sub <= 0.72) ? Math.Sin((sub - 0.45) / 0.27 * Math.PI) : 0.0;
                float slideX = 285f, slideY = 262f, slideW = 1580f, slideH = 740f;
                float cardCx = slideX + slideW * 0.5f, cardCy = slideY + slideH * 0.5f;

                using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(bgBmp))
                    {
                        DrawNativePowerPointShell(g, activeBtnIndex: 7, pressAmount: press, slideThumbIndex: 3);
                        DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: true);
                    }
                    sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                }
                var pv = StandardGlass(cardCx, cardCy, 340, 340, 170, 2.0, 0, -55);
                CopyPixelsToBitmap(sess.RenderOpaqueFrame(pv), dst);

                using (var g = CreateGraphics(dst))
                {
                    float bx = RibbonBtnXs[7], by = RibbonBtnY;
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

            double k = (u - 0.24) / 0.76;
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
            }
        }

        /* ================================================================
           Scene 8 (34.5 - 41.5s): 4 Beats — Beat 4 = Desktop -> Laptop .pptx Drag
           ================================================================ */
        private static void RenderScene8RhythmCuts(double u, double globalT, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            int beat = Math.Min(3, (int)(u * 4.0));
            double bu = Clamp01(u * 4.0 - beat);

            if (beat == 3)
            {
                RenderScene8PortableDevices(bu, punch, sess, dst);
                return;
            }

            double pop = SpringOut(Clamp01(bu / 0.45));
            bool dark = (beat % 2 == 1);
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

        private static void RenderScene8PortableDevices(double bu, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            double drag = EaseAppleMorph(Clamp01((bu - 0.14) / 0.56));
            bool landed = bu >= 0.68;
            double pop = landed ? SpringOut(Clamp01((bu - 0.68) / 0.28)) : 0.0;

            float dScreenX = 240f, dScreenY = 270f, dScreenW = 620f, dScreenH = 390f;
            float lScreenX = 1090f, lScreenY = 335f, lScreenW = 590f, lScreenH = 370f;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    using (var lg = new LinearGradientBrush(new Rectangle(0, 0, W, H), Color.FromArgb(247, 248, 252), Color.FromArgb(236, 239, 246), 35f))
                        g.FillRectangle(lg, 0, 0, W, H);

                    // 左侧：台式电脑（iMac / Studio Display 风格）
                    DrawDesktopMonitor(g, dScreenX, dScreenY, dScreenW, dScreenH, _photoBg);
                    DrawText(g, "我的电脑 · 已装插件", _ffMed, 30f, Color.FromArgb(88, 92, 100), dScreenX + dScreenW * 0.5f, 835f, StringAlignment.Center);

                    // 右侧：笔记本电脑（MacBook 风格）
                    DrawLaptopDevice(g, lScreenX, lScreenY, lScreenW, lScreenH, _photoBg);
                    DrawText(g, "另一台电脑 · 无需插件", _ffMed, 30f, Color.FromArgb(88, 92, 100), lScreenX + lScreenW * 0.5f, 835f, StringAlignment.Center);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            // 左侧桌面始终有一块玻璃，右侧笔记本落盘后立刻弹出同样通透的玻璃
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

                // 拖动中的 .pptx 文件图标与鼠标
                if (!landed)
                {
                    float fx = (float)Lerp(dScreenX + dScreenW * 0.5f, lScreenX + lScreenW * 0.5f, drag);
                    float fy = (float)Lerp(dScreenY + dScreenH * 0.5f, lScreenY + lScreenH * 0.5f, drag) - (float)(Math.Sin(drag * Math.PI) * 70f);
                    DrawPptxFileChip(g, fx, fy);
                    DrawCursor(g, fx + 26f, fy + 22f, bu > 0.12 && bu < 0.68);
                }
                else
                {
                    DrawCursor(g, lScreenX + lScreenW * 0.5f + 26f, lScreenY + lScreenH * 0.5f + 22f, false);
                }
            }
        }

        /* ================================================================
           Scene 9 (41.5 - end): Keynote Finale
           ================================================================ */
        private static void RenderScene9Finale(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);

            double enter = EaseOutExpo(Clamp01(u / 0.35));
            double scale = 0.88 + 0.12 * enter;
            var hero = StandardGlass(W / 2.0, H / 2.0 - 20.0, 880 * scale, 340 * scale, 72 * scale, 4.0, 0, -75 + u * 130);
            hero["bezel"] = 28.0; hero["thickness"] = 60.0; hero["dispersion"] = 0.28; hero["spec"] = 1.45 + energy * 0.25;
            hero["tint"] = 0.06; hero["opacity"] = SmoothStep(0.0, 0.14, u);

            CopyPixelsToBitmap(sess.RenderOpaqueFrame(hero), dst);

            using (var g = CreateGraphics(dst))
            {
                double ta = SmoothStep(0.08, 0.35, u);
                double sa = SmoothStep(0.22, 0.50, u);
                DrawText(g, "Liquid Glass", _ffSemi, 102f, Color.FromArgb((int)(ta * 245), 29, 29, 31), W / 2f, H / 2f - 54f, StringAlignment.Center);
                DrawText(g, "v5.0  ·  for PowerPoint", _ffMed, 34f, Color.FromArgb((int)(sa * 205), 68, 72, 82), W / 2f, H / 2f + 46f, StringAlignment.Center);
                DrawText(g, "现已开源，开箱即用。", _ffMed, 32f, Color.FromArgb((int)(sa * 175), 95, 98, 108), W / 2f, H / 2f + 235f, StringAlignment.Center);
            }
        }

        /* ================================================================
           原生 PowerPoint UI & 设备绘制（对标真实 Office 界面）
           ================================================================ */
        private static void DrawNativePowerPointShell(Graphics g, int activeBtnIndex, double pressAmount, int slideThumbIndex)
        {
            // Office 浅灰底板 (#F3F3F3)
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

            // 分组竖线
            float[] divXs = { 392f, 515f, 740f, 980f };
            using (var dpen = new Pen(Color.FromArgb(230, 232, 236), 1.5f))
                foreach (float dx in divXs) g.DrawLine(dpen, dx, 108f, dx, 212f);

            // 底部分组名称
            DrawText(g, "玻璃", _ffReg, 14f, Color.FromArgb(115, 118, 124), 250f, 212f, StringAlignment.Center);
            DrawText(g, "预设样式", _ffReg, 14f, Color.FromArgb(115, 118, 124), 455f, 212f, StringAlignment.Center);
            DrawText(g, "参数与层级", _ffReg, 14f, Color.FromArgb(115, 118, 124), 628f, 212f, StringAlignment.Center);
            DrawText(g, "动画与切换", _ffReg, 14f, Color.FromArgb(115, 118, 124), 855f, 212f, StringAlignment.Center);

            string[] btns = { "应用玻璃", "刷新背景", "移除玻璃", "样式预设", "参数面板", "上/下移", "录制动画", "页面切换" };
            for (int i = 0; i < btns.Length; i++)
            {
                bool active = (i == activeBtnIndex);
                float sc = active ? (float)(1.0 - pressAmount * 0.08) : 1.0f;
                float bw = 82f * sc, bh = 94f * sc;
                float bx = RibbonBtnXs[i] - bw * 0.5f, by = RibbonBtnY - bh * 0.5f - 6f;

                if (active)
                {
                    using (var hbr = new SolidBrush(Color.FromArgb((int)(24 + pressAmount * 40), 196, 62, 28)))
                        FillRoundedRect(g, hbr, bx, by, bw, bh, 8f);
                    using (var hpen = new Pen(Color.FromArgb(170, 196, 62, 28), 2f))
                        DrawRoundedRectPath(g, hpen, bx, by, bw, bh, 8f);
                }

                DrawFluentButtonGlyph(g, i, RibbonBtnXs[i], by + 30f, sc);
                DrawText(g, btns[i], active ? _ffMed : _ffReg, 15f, Color.FromArgb(38, 40, 44),
                    RibbonBtnXs[i], by + 74f, StringAlignment.Center);
            }

            // 左侧缩略图栏 (x: 0..220, y: 236..1040)
            using (var sdiv = new Pen(Color.FromArgb(222, 224, 228), 1.5f))
                g.DrawLine(sdiv, 220f, 236f, 220f, H - 34f);

            for (int t = 1; t <= 4; t++)
            {
                float ty = 264f + (t - 1) * 126f;
                DrawText(g, t.ToString(), _ffReg, 14f, Color.FromArgb(100, 102, 108), 22f, ty + 48f, StringAlignment.Center);
                using (var tb = new SolidBrush(Color.White))
                    FillRoundedRect(g, tb, 40f, ty, 156f, 92f, 4f);
                if (t == slideThumbIndex)
                {
                    using (var tpen = new Pen(Color.FromArgb(196, 62, 28), 3f))
                        DrawRoundedRectPath(g, tpen, 40f, ty, 156f, 92f, 4f);
                }
                else
                {
                    using (var tpen = new Pen(Color.FromArgb(210, 212, 218), 1.2f))
                        DrawRoundedRectPath(g, tpen, 40f, ty, 156f, 92f, 4f);
                }
            }

            // 中央画布区灰底 (#E8E8E8)
            using (var ws = new SolidBrush(Color.FromArgb(232, 232, 235)))
                g.FillRectangle(ws, 221f, 236f, W - 221f, H - 270f);

            // 底部状态栏
            using (var sb = new SolidBrush(Color.FromArgb(243, 243, 243)))
                g.FillRectangle(sb, 0f, H - 34f, W, 34f);
            DrawText(g, "幻灯片 第 " + slideThumbIndex + " 页，共 4 页", _ffReg, 14f, Color.FromArgb(95, 98, 104), 24f, H - 17f, StringAlignment.Near);
        }

        private static void DrawFluentButtonGlyph(Graphics g, int idx, float cx, float cy, float sc)
        {
            float s = 20f * sc;
            using (var penBlue = new Pen(Color.FromArgb(0, 120, 212), 2.4f))
            using (var penDark = new Pen(Color.FromArgb(62, 66, 74), 2.2f))
            {
                switch (idx)
                {
                    case 0: // 应用玻璃：双层重叠方框
                        g.DrawRectangle(penDark, cx - s, cy - s * 0.8f, s * 1.2f, s * 1.1f);
                        using (var br = new SolidBrush(Color.FromArgb(200, 225, 248)))
                            g.FillRectangle(br, cx - s * 0.35f, cy - s * 0.25f, s * 1.25f, s * 1.1f);
                        g.DrawRectangle(penBlue, cx - s * 0.35f, cy - s * 0.25f, s * 1.25f, s * 1.1f);
                        break;
                    case 1: // 刷新
                        using (var p = new Pen(Color.FromArgb(33, 163, 102), 2.5f))
                            g.DrawArc(p, cx - s * 0.7f, cy - s * 0.7f, s * 1.4f, s * 1.4f, 30, 290);
                        break;
                    case 2: // 移除
                        using (var p = new Pen(Color.FromArgb(209, 52, 56), 2.6f))
                        {
                            g.DrawLine(p, cx - s * 0.6f, cy - s * 0.6f, cx + s * 0.6f, cy + s * 0.6f);
                            g.DrawLine(p, cx + s * 0.6f, cy - s * 0.6f, cx - s * 0.6f, cy + s * 0.6f);
                        }
                        break;
                    case 6: // 录制动画：星星+轨迹
                        using (var p = new Pen(Color.FromArgb(196, 62, 28), 2.5f))
                        {
                            g.DrawEllipse(p, cx - s * 0.75f, cy - s * 0.75f, s * 1.5f, s * 1.5f);
                            using (var br = new SolidBrush(Color.FromArgb(196, 62, 28)))
                                g.FillPolygon(br, new[] { new PointF(cx - 4, cy - 8), new PointF(cx + 10, cy), new PointF(cx - 4, cy + 8) });
                        }
                        break;
                    case 7: // 页面切换：双幻灯片滑动箭头
                        g.DrawRectangle(penDark, cx - s * 0.85f, cy - s * 0.55f, s * 0.9f, s * 1.1f);
                        g.DrawRectangle(penBlue, cx - s * 0.05f, cy - s * 0.55f, s * 0.9f, s * 1.1f);
                        break;
                    default:
                        g.DrawRectangle(penDark, cx - s * 0.65f, cy - s * 0.65f, s * 1.3f, s * 1.3f);
                        break;
                }
            }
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
            // 金属支架底座
            using (var stand = new SolidBrush(Color.FromArgb(198, 202, 210)))
            {
                g.FillRectangle(stand, sx + sw * 0.5f - 48f, sy + sh + 26f, 96f, 82f);
                FillRoundedRect(g, stand, sx + sw * 0.5f - 115f, sy + sh + 102f, 230f, 14f, 7f);
            }
            // 显示器外框
            using (var bezel = new SolidBrush(Color.FromArgb(28, 30, 36)))
                FillRoundedRect(g, bezel, sx - 16f, sy - 16f, sw + 32f, sh + 52f, 20f);
            if (screenImg != null)
                g.DrawImage(screenImg, sx, sy, sw, sh);
        }

        private static void DrawLaptopDevice(Graphics g, float sx, float sy, float sw, float sh, Bitmap screenImg)
        {
            // 屏幕外盖
            using (var bezel = new SolidBrush(Color.FromArgb(28, 30, 36)))
                FillRoundedRect(g, bezel, sx - 14f, sy - 14f, sw + 28f, sh + 28f, 16f);
            if (screenImg != null)
                g.DrawImage(screenImg, sx, sy, sw, sh);
            // 笔记本铝制底座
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

        private static void DrawTitlePill(Graphics g, string text, float cx, float cy)
        {
            using (var br = new SolidBrush(Color.FromArgb(228, 28, 30, 36)))
                FillRoundedRect(g, br, cx - 220f, cy - 36f, 440f, 72f, 36f);
            DrawText(g, text, _ffSemi, 36f, Color.White, cx, cy, StringAlignment.Center);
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
                FillRoundedRect(g, br, cx - 240f, cy - 36f, 480f, 72f, 36f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 140), 255, 255, 255), 2f))
                DrawRoundedRectPath(g, pen, cx - 240f, cy - 36f, 480f, 72f, 36f);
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

                float[] rowYs = { 340f, 605f, 870f };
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
            float d = Math.Max(2f, r * 2f);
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
