using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using LiquidGlass.Media;

namespace enctest
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            if (args.Length >= 3 && args[0] == "thr")
            {
                int rc = 9;
                var th = new System.Threading.Thread(delegate () { rc = FromDir(args[1], args[2], 30); });
                th.SetApartmentState(System.Threading.ApartmentState.MTA);
                th.Start(); th.Join();
                return rc;
            }
            if (args.Length >= 3 && args[0] == "dir") return FromDir(args[1], args[2], args.Length > 3 ? int.Parse(args[3]) : 30);

            string outPath = args.Length > 0 ? args[0] : Path.Combine(Path.GetTempPath(), "lg_enctest.mp4");
            int w = 1280, h = 720, fps = 30, frames = 90;

            try
            {
                Mf.Check(Mf.MFStartup(Mf.MF_VERSION, 0), "MFStartup");
                using (var writer = new Mp4Writer(outPath, w, h, fps, 8000000))
                {
                    var bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb);
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    for (int i = 0; i < frames; i++)
                    {
                        using (var g = Graphics.FromImage(bmp))
                        {
                            Draw(g, w, h, i / (double)(frames - 1));
                        }
                        var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                        try { writer.WriteFrame(data.Scan0, data.Stride); }
                        finally { bmp.UnlockBits(data); }
                    }
                    sw.Stop();
                    Console.WriteLine("frames=" + frames + " encode=" + sw.ElapsedMilliseconds + "ms");
                    bmp.Dispose();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("FAIL " + ex.GetType().Name + ": " + ex.Message);
                return 1;
            }
            finally { try { Mf.MFShutdown(); } catch { } }

            var fi = new FileInfo(outPath);
            Console.WriteLine("OK " + outPath + " " + (fi.Exists ? fi.Length / 1024 + " KB" : "缺失"));
            return fi.Exists && fi.Length > 4096 ? 0 : 2;
        }

        /// <summary>把目录里的 f0000.jpg 序列编码成 MP4。</summary>
        private static int FromDir(string dir, string outPath, int fps)
        {
            var files = Directory.GetFiles(dir, "*.jpg");
            Array.Sort(files, StringComparer.Ordinal);
            if (files.Length == 0) { Console.WriteLine("没有帧"); return 1; }

            int w, h;
            using (var probe = new Bitmap(files[0])) { w = probe.Width; h = probe.Height; }
            w &= ~1; h &= ~1;   // H.264 要求偶数尺寸

            try
            {
                Mf.Check(Mf.MFStartup(Mf.MF_VERSION, 0), "MFStartup");
                using (var writer = new Mp4Writer(outPath, w, h, fps, 12000000))
                {
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    var bmp = new Bitmap(w, h, PixelFormat.Format32bppRgb);
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        foreach (var f in files)
                        {
                            using (var src = Image.FromFile(f))
                                g.DrawImage(src, new Rectangle(0, 0, w, h));
                            var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                            try { writer.WriteFrame(data.Scan0, data.Stride); }
                            finally { bmp.UnlockBits(data); }
                        }
                    }
                    sw.Stop();
                    Console.WriteLine("frames=" + files.Length + " encode=" + sw.ElapsedMilliseconds + "ms");
                    bmp.Dispose();
                }
            }
            catch (Exception ex) { Console.WriteLine("FAIL " + ex.Message); return 1; }
            finally { try { Mf.MFShutdown(); } catch { } }

            var fi = new FileInfo(outPath);
            Console.WriteLine("OK " + outPath + " " + fi.Length / 1024 + " KB");
            return 0;
        }

        private static void Draw(Graphics g, int w, int h, double t)        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.FromArgb(18, 20, 30));

            // 背景：便于看出玻璃有没有正确折射
            using (var lg = new LinearGradientBrush(new Rectangle(0, 0, w, h),
                       Color.FromArgb(40, 60, 120), Color.FromArgb(120, 40, 90), 35f))
                g.FillRectangle(lg, 0, 0, w, h);
            for (int i = 0; i < 24; i++)
            {
                using (var b = new SolidBrush(Color.FromArgb(30, 255, 255, 255)))
                    g.FillEllipse(b, 40 + i * 52, 80 + (int)(60 * Math.Sin(i * 0.7)), 26, 26);
            }

            // 朝向标记：文字与箭头必须正立
            using (var f = new Font("Segoe UI", 42, FontStyle.Bold))
            using (var b = new SolidBrush(Color.White))
            {
                g.DrawString("TOP", f, b, 40, 20);
                g.FillPolygon(b, new[] { new Point(240, 40), new Point(220, 80), new Point(260, 80) });
            }

            // 运动玻璃
            int cx = (int)(200 + t * (w - 400));
            int cy = (int)(h * 0.55 + 60 * Math.Sin(t * Math.PI * 2));
            int cw = 420, ch = 260;
            var rect = new Rectangle(cx - cw / 2, cy - ch / 2, cw, ch);
            using (var path = Round(rect, 60))
            {
                using (var fill = new SolidBrush(Color.FromArgb(70, 255, 255, 255)))
                    g.FillPath(fill, path);
                using (var pen = new Pen(Color.FromArgb(220, 255, 255, 255), 3f))
                    g.DrawPath(pen, path);
            }
            using (var f = new Font("Segoe UI", 28))
            using (var b = new SolidBrush(Color.FromArgb(240, 255, 255, 255)))
            {
                var s = "FRAME " + (int)(t * 100);
                var sz = g.MeasureString(s, f);
                g.DrawString(s, f, b, cx - sz.Width / 2, cy - sz.Height / 2);
            }
        }

        private static GraphicsPath Round(Rectangle r, int rad)
        {
            var p = new GraphicsPath();
            int d = rad * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }
}
