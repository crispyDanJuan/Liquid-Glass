using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using System.Windows.Automation;

namespace pptest
{
    /// <summary>端到端验证：应用玻璃 → 参数实时重渲染（原地换图）→ 打开停靠面板 → 截图。</summary>
    internal class Program
    {
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr h);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr h, int c);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hh, bool repaint);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private static string _root = @"G:\AI\WBD_LiquidGlass";
        private static string _out = @"G:\AI\WBD_LiquidGlass\out\pane";

        private static void Say(string s)
        {
            Console.WriteLine(s);
            Console.Out.Flush();
        }

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length > 0 && args[0].Contains(":")) _root = args[0];
            _out = Path.Combine(_root, "out", "pane");
            Directory.CreateDirectory(_out);

            var sw = Stopwatch.StartNew();
            dynamic app = null;
            try
            {
                Say("== 启动 PowerPoint ==");
                app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
                app.Visible = -1;

                if (Array.IndexOf(args, "probe") >= 0) return Probe(app);
                if (Array.IndexOf(args, "paneui") >= 0) return PaneUi();
                if (Array.IndexOf(args, "tree") >= 0) return Tree(app);
                if (Array.IndexOf(args, "bar") >= 0) return BarTest(app);
                if (Array.IndexOf(args, "dock") >= 0) return DockTest(app);
                if (Array.IndexOf(args, "capsule") >= 0) return Capsule(app);
                if (Array.IndexOf(args, "panetest") >= 0) return PaneTest(app);
                if (Array.IndexOf(args, "preset") >= 0) return Preset(app);
                if (Array.IndexOf(args, "paneui2") >= 0) return PaneUi2();
                if (Array.IndexOf(args, "dock3") >= 0) return Dock3(app);
                if (Array.IndexOf(args, "dock4") >= 0) return Dock4(app);
                if (Array.IndexOf(args, "dock5") >= 0) return Dock5(app);
                if (Array.IndexOf(args, "ribbon") >= 0) return Ribbon(app);
                if (Array.IndexOf(args, "preset2") >= 0) return Preset2(app);
                if (Array.IndexOf(args, "fix1") >= 0) return Fix1(app);
                if (Array.IndexOf(args, "scope") >= 0) return Scope(app);
                if (Array.IndexOf(args, "stepui") >= 0) return StepUi(app);
                if (Array.IndexOf(args, "recap") >= 0) return Recap(app);
                if (Array.IndexOf(args, "copy") >= 0) return CopyTest(app);
                if (Array.IndexOf(args, "stack") >= 0) return StackTest(app);
                if (Array.IndexOf(args, "sel") >= 0) return SelTest(app);
                if (Array.IndexOf(args, "life") >= 0) return LifeTest(app);
                if (Array.IndexOf(args, "drag") >= 0) return DragTest(app);
                if (Array.IndexOf(args, "selglass") >= 0) return SelGlassTest(app);
                if (Array.IndexOf(args, "updwhite") >= 0) return UpdWhiteTest(app);
                if (Array.IndexOf(args, "ghostwhite") >= 0) return GhostWhiteTest(app);
                if (Array.IndexOf(args, "stuck") >= 0) return StuckPreviewTest(app);
                if (Array.IndexOf(args, "bgmove") >= 0) return BgMoveTest(app);
                if (Array.IndexOf(args, "anim") >= 0) return AnimTest(app);
                if (Array.IndexOf(args, "animui") >= 0) return AnimUi();
                if (Array.IndexOf(args, "matcheck") >= 0) return MatCheck(app);
                if (Array.IndexOf(args, "flow2") >= 0) return Flow2(app);

                dynamic pres = NewPres(app);
                pres.PageSetup.SlideWidth = 960;
                pres.PageSetup.SlideHeight = 540;
                dynamic slide = pres.Slides.Add(1, 12);

                slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"),
                    0, -1, 0, 0, 960, 540).Name = "BG";

                dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
                sh.Name = "Card";
                sh.Fill.ForeColor.RGB = 0x2B1E1B;
                sh.Line.Visible = 0;
                sh.TextFrame.TextRange.Text = "Liquid Glass";
                sh.TextFrame.TextRange.Font.Size = 28;
                sh.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
                sh.Select();

                Say("== 应用玻璃 ==");
                var c = new LiquidGlassAddin.Connect();
                sw.Restart();
                c.InsertWithApp(app);
                Say("   " + sw.ElapsedMilliseconds + "ms");

                dynamic g0 = FindGlass(slide);
                int id0 = (int)g0.Id;
                int count0 = (int)slide.Shapes.Count;
                Shot(slide, "1-before");
                Say("   glass id=" + id0 + " shapes=" + count0);

                Say("== 实时改参数：模糊 13 → 45 ==");
                sw.Restart();
                c.LiveWithApp(app, "blur", 45);
                string r = Pump(c, 12000);
                Say("   " + sw.ElapsedMilliseconds + "ms -> " + r);

                dynamic g1 = FindGlass(slide);
                Say("   glass id=" + (int)g1.Id + " shapes=" + (int)slide.Shapes.Count +
                    "（id 不变=原地换图，没删没插）");
                Shot(slide, "2-after-blur");

                Say("== 实时改参数：光照 -55 → 60 ==");
                sw.Restart();
                c.LiveWithApp(app, "lightDeg", 60);
                r = Pump(c, 12000);
                Say("   " + sw.ElapsedMilliseconds + "ms -> " + r);
                Shot(slide, "3-after-light");

                Say("== 参数是否写进 Tag ==");
                string raw = Convert.ToString(FindGlass(slide).Tags["LG_Data"]);
                Say("   blur=" + Field(raw, "\"blur\"") + " lightDeg=" + Field(raw, "\"lightDeg\"") +
                    " refract=" + Field(raw, "\"refract\""));

                try { Say("   ribbon h=" + app.CommandBars["Ribbon"].Height); }
                catch (Exception ex) { Say("   ribbon 取不到: " + ex.Message); }
                Say("== 打开参数面板 ==");
                c.ShowPaneWithApp(app);
                // 宿主没有消息泵，窗口就不会重绘 —— 手动泵一会儿
                var tw = Environment.TickCount;
                while (Environment.TickCount - tw < 2500) { Application.DoEvents(); Thread.Sleep(15); }
                DumpWindows();
                ShotWindow(app, "4-pane");

                Say("== 探针：Fill.UserPicture 对图片形状是否有效 ==");
                string red = Path.Combine(_out, "_red.png");
                using (var b = new Bitmap(60, 60)) using (var g = Graphics.FromImage(b))
                { g.Clear(Color.Red); b.Save(red, ImageFormat.Png); }
                dynamic gl = FindGlass(slide);
                try
                {
                    gl.Fill.UserPicture(red);
                    Say("   UserPicture 调用成功");
                }
                catch (Exception ex) { Say("   UserPicture EX: " + ex.Message); }
                Shot(slide, "5-red-probe");

                Say("DONE");
                return 0;
            }
            catch (Exception ex)
            {
                Say("EX: " + ex);
                return 1;
            }
            finally
            {
                CloseAllPres(app);
            }
        }

        /// <summary>测试里开出来的演示文稿都记在这，收尾时全部关掉，别在桌面上留一堆 PowerPoint 窗口。</summary>
        private static readonly System.Collections.Generic.List<dynamic> _pres =
            new System.Collections.Generic.List<dynamic>();

        private static dynamic NewPres(dynamic app)
        {
            dynamic p = app.Presentations.Add();
            _pres.Add(p);
            return p;
        }

        private static void CloseAllPres(dynamic app)
        {
            foreach (var p in _pres)
            {
                try { p.Saved = -1; } catch { }      // 标成"已保存"，Close 就不弹是否保存
                try { p.Close(); } catch { }
            }
            _pres.Clear();
            try
            {
                // 一个演示文稿都不剩了才退出，避免把用户自己开着的文件一起关掉
                if (app != null && (int)app.Presentations.Count == 0) app.Quit();
            }
            catch { }
        }

        private static int Probe(dynamic app)
        {
            Say("Version=" + app.Version);
            try
            {
                dynamic panes = app.CustomTaskPanes;
                Say("CustomTaskPanes ok, count=" + panes.Count);
            }
            catch (Exception ex) { Say("CustomTaskPanes EX: " + ex.GetType().Name + " " + ex.Message); }

            try
            {
                object v = app.GetType().InvokeMember("CustomTaskPanes",
                    System.Reflection.BindingFlags.GetProperty, null, app, null);
                Say("InvokeMember ok: " + v);
            }
            catch (Exception ex) { Say("InvokeMember EX: " + ex.Message); }

            try
            {
                dynamic win = app.ActiveWindow;
                Say("ActiveWindow HWND=" + (int)win.HWND);
            }
            catch (Exception ex) { Say("ActiveWindow EX: " + ex.Message); }

            try
            {
                dynamic panes = app.CustomTaskPanes;
                dynamic p = panes.Add(new System.Windows.Forms.Panel(), "t", app.ActiveWindow);
                Say("Add ok: " + p);
            }
            catch (Exception ex) { Say("Add EX: " + ex.GetType().Name + " " + ex.Message); }

            return 0;
        }

        /* ---- 窗口树探测：看 PowerPoint 的幻灯片区/任务窗格是不是可缩放的子窗口 ---- */
        private delegate bool EnumChildProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumChildProc cb, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool ScreenToClient(IntPtr h, ref POINT p);

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X, Y; }

        private static string Cls(IntPtr h)
        {
            var sb = new System.Text.StringBuilder(256);
            GetClassName(h, sb, 256);
            return sb.ToString();
        }

        private static void DumpTree(IntPtr root, string tag)
        {
            Say("---- " + tag + " ----");
            RECT rr; GetWindowRect(root, out rr);
            Say("   root(" + Cls(root) + ") " + (rr.Right - rr.Left) + "x" + (rr.Bottom - rr.Top));
            EnumChildWindows(root, (h, l) =>
            {
                if (!IsWindowVisible(h)) return true;
                RECT r; GetWindowRect(h, out r);
                int w = r.Right - r.Left, ht = r.Bottom - r.Top;
                if (w < 40 || ht < 40) return true;
                var t = new System.Text.StringBuilder(128);
                GetWindowText(h, t, 128);
                Say("   " + Cls(h) + "  " + w + "x" + ht + " @ " + (r.Left - rr.Left) + "," + (r.Top - rr.Top) +
                    (t.Length > 0 ? "  \"" + t + "\"" : ""));
                return true;
            }, IntPtr.Zero);
        }

        [DllImport("user32.dll")] private static extern IntPtr SetParent(IntPtr child, IntPtr parent);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);

        private static int DockTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            Thread.Sleep(1200);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }

            try { app.CommandBars.ExecuteMso("SelectionPane"); Say("SelectionPane ok"); }
            catch (Exception ex) { Say("SelectionPane EX " + ex.Message); return 1; }
            Thread.Sleep(2000);

            IntPtr bar = IntPtr.Zero, work = IntPtr.Zero;
            EnumChildWindows(h, (w, l) =>
            {
                if (!IsWindowVisible(w)) return true;
                if (Cls(w) != "MsoCommandBar") return true;
                var t = new System.Text.StringBuilder(128);
                GetWindowText(w, t, 128);
                if (t.ToString() != "选择") return true;
                bar = w;
                EnumChildWindows(w, (c, l2) =>
                {
                    if (Cls(c) == "MsoWorkPane") { work = c; return false; }
                    return true;
                }, IntPtr.Zero);
                return false;
            }, IntPtr.Zero);
            Say("bar=" + bar + " work=" + work);
            IntPtr target = work != IntPtr.Zero ? work : bar;
            if (target == IntPtr.Zero) return 1;

            RECT br2; GetWindowRect(bar, out br2);
            Say("bar rect " + (br2.Right - br2.Left) + "x" + (br2.Bottom - br2.Top));
            RECT tr = br2;

            // 先建成"子窗口"再跨进程塞进 PowerPoint 的停靠栏，WinForms 才不会把父窗口改回去
            var holder = new Panel();
            var dummy = holder.Handle;
            var f = new Form
            {
                FormBorderStyle = FormBorderStyle.None,
                ShowInTaskbar = false,
                StartPosition = FormStartPosition.Manual,
                BackColor = Color.White,
                TopLevel = false,
                Parent = holder,
                Width = tr.Right - tr.Left,
                Height = tr.Bottom - tr.Top
            };
            var lab = new Label
            {
                Text = "液态玻璃 · 塞进停靠区的子窗口", Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(250, 249, 248), ForeColor = Color.Black,
                TextAlign = ContentAlignment.TopLeft, Padding = new Padding(16)
            };
            f.Controls.Add(lab);
            f.Show();
            Application.DoEvents();

            IntPtr old = SetParent(f.Handle, bar != IntPtr.Zero ? bar : target);
            int e1 = Marshal.GetLastWin32Error();
            Say("SetParent old=" + old + " err=" + e1 + " parent=" + GetParent(f.Handle) + " bar=" + bar);
            SetWindowPos(f.Handle, IntPtr.Zero, 0, 0, tr.Right - tr.Left, tr.Bottom - tr.Top, 0x0020 | 0x0040);
            for (int i = 0; i < 20; i++) { Application.DoEvents(); Thread.Sleep(30); }
            Say("after pump parent=" + GetParent(f.Handle));

            SetForegroundWindow(h);
            Thread.Sleep(1200);
            RECT wr; GetWindowRect(h, out wr);
            using (var bmp = new Bitmap(wr.Right - wr.Left, wr.Bottom - wr.Top))
            using (var g = Graphics.FromImage(bmp))
            {
                g.CopyFromScreen(wr.Left, wr.Top, 0, 0, new Size(wr.Right - wr.Left, wr.Bottom - wr.Top));
                bmp.Save(Path.Combine(_out, "7-dock.png"), ImageFormat.Png);
            }
            Say("截图 7-dock.png");
            return 0;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr h);
        [DllImport("user32.dll")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr ctx);

        private static int BarTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            Thread.Sleep(1500);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }

            DumpTree(h, "before");

            dynamic cb = null;
            try
            {
                cb = app.CommandBars.Add("液态玻璃", 3, Type.Missing, true);   // msoBarRight
                Say("Add ok type=" + cb.Type + " pos=" + cb.Position + " w=" + cb.Width);
            }
            catch (Exception ex) { Say("Add EX: " + ex.Message); return 1; }

            try
            {
                dynamic ctl = cb.Controls.Add(1);      // msoControlButton
                ctl.Caption = "LG";
                ctl.Visible = true;
                Say("ctl added, bar controls=" + cb.Controls.Count + " type=" + cb.Type + " pos=" + cb.Position);
            }
            catch (Exception ex) { Say("ctl EX " + ex.Message); }

            try { cb.Visible = true; Say("visible"); } catch (Exception ex) { Say("vis EX " + ex.Message); }
            try { Say("bar width=" + cb.Width + " height=" + cb.Height + " rowIndex=" + cb.RowIndex); } catch (Exception ex) { Say("wh EX " + ex.Message); }
            Thread.Sleep(1200);
            try { cb.Width = 326; Say("w set -> " + cb.Width); } catch (Exception ex) { Say("width EX " + ex.Message); }
            Thread.Sleep(1200);
            DumpTree(h, "after custom bar");

            // 找我们的 MsoCommandBar 子窗口
            IntPtr bar = IntPtr.Zero;
            EnumChildWindows(h, (w, l) =>
            {
                if (!IsWindowVisible(w)) return true;
                var t = new System.Text.StringBuilder(128);
                GetWindowText(w, t, 128);
                if (t.ToString() == "液态玻璃") { bar = w; return false; }
                return true;
            }, IntPtr.Zero);
            Say("bar hwnd=" + bar + " class=" + (bar == IntPtr.Zero ? "-" : Cls(bar)));
            if (bar != IntPtr.Zero)
            {
                RECT rr; GetWindowRect(bar, out rr);
                Say("   bar rect " + (rr.Right - rr.Left) + "x" + (rr.Bottom - rr.Top) + " @ " + rr.Left + "," + rr.Top);
                EnumChildWindows(bar, (w, l) =>
                {
                    RECT r; GetWindowRect(w, out r);
                    var t = new System.Text.StringBuilder(128); GetWindowText(w, t, 128);
                    Say("   child " + Cls(w) + " " + (r.Right - r.Left) + "x" + (r.Bottom - r.Top) + " vis=" + IsWindowVisible(w) + " \"" + t + "\"");
                    return true;
                }, IntPtr.Zero);
            }
            return 0;
        }

        private static int Tree(dynamic app)
        {            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            try { app.ActiveWindow.View.Zoom = 80; } catch (Exception ex) { Say("zoom EX " + ex.Message); }
            Thread.Sleep(1500);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }
            Say("hwnd=" + h + " class=" + Cls(h));

            DumpTree(h, "普通视图（无任务窗格）");

            try { app.CommandBars.ExecuteMso("AnimationPane"); Say("ExecuteMso AnimationPane ok"); }
            catch (Exception ex) { Say("ExecuteMso EX: " + ex.Message); }
            Thread.Sleep(2000);
            DumpTree(h, "打开动画窗格后");

            try { app.CommandBars.ExecuteMso("SelectionPane"); Thread.Sleep(1500); DumpTree(h, "切到选择窗格"); }
            catch (Exception ex) { Say("SelectionPane EX: " + ex.Message); }

            return 0;
        }

        private static int PaneTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            Thread.Sleep(500);

            Say("== 打开面板 ==");
            c.ShowPaneWithApp(app);
            PumpIdle(2200);
            ShotWindow(app, "p1-open");

            Say("== 关闭面板 ==");
            c.HidePaneWithApp(app);
            PumpIdle(1800);
            ShotWindow(app, "p2-closed");

            Say("== 再打开 ==");
            c.ShowPaneWithApp(app);
            PumpIdle(2200);
            ShotWindow(app, "p3-reopen");

            Say("== 模拟用户点「选择窗格」（此时停靠区被我们占着）==");
            app.CommandBars.ExecuteMso("SelectionPane");
            PumpIdle(6000);
            ShotWindow(app, "p4-yield");
            return 0;
        }

        private static int Preset(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "普通玻璃";
            sh.TextFrame.TextRange.Font.Size = 24;
            sh.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            sh.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(600);
            Shot(slide, "m0-std");

            Say("== 换成普通玻璃 ==");
            c.SetMaterialWithApp(app, "普通玻璃");
            PumpIdle(2500);
            Shot(slide, "m1-ios");
            return 0;
        }

        private static int Flow2(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();

            var c = new LiquidGlassAddin.Connect();
            var sw = Stopwatch.StartNew();
            c.InsertWithApp(app);
            Say("apply#1 " + sw.ElapsedMilliseconds + "ms");

            Say("== 打开面板 ==");
            c.ShowPaneWithApp(app);
            PumpIdle(1800);
            ShotWindow(app, "f1-open");

            Say("== 模拟点「选择」 ==");
            app.CommandBars.ExecuteMso("SelectionPane");
            PumpIdle(2500);
            ShotWindow(app, "f2-selection");

            Say("== 再次打开面板 ==");
            c.ShowPaneWithApp(app);
            PumpIdle(1800);
            ShotWindow(app, "f3-reopen");

            Say("== 再应用一次玻璃 ==");
            sh.Select();
            sw.Restart();
            c.InsertWithApp(app);
            Say("apply#2 " + sw.ElapsedMilliseconds + "ms shapes=" + slide.Shapes.Count);
            ShotWindow(app, "f4-apply");
            return 0;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr h, uint cmd);
        [DllImport("user32.dll")] private static extern int GetDlgCtrlID(IntPtr h);

        private static int Dock4(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();
            Thread.Sleep(1200);

            app.CommandBars.ExecuteMso("SelectionPane");
            PumpIdle(2200);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }

            IntPtr bar = IntPtr.Zero, work = IntPtr.Zero;
            EnumChildWindows(h, (w, l) =>
            {
                if (!IsWindowVisible(w) || Cls(w) != "MsoCommandBar") return true;
                var t = new System.Text.StringBuilder(128);
                GetWindowText(w, t, 128);
                if (t.ToString() != "选择") return true;
                bar = w;
                EnumChildWindows(w, (c, l2) => { if (Cls(c) == "MsoWorkPane") { work = c; return false; } return true; }, IntPtr.Zero);
                return false;
            }, IntPtr.Zero);
            Say("bar=" + bar + " work=" + work);

            var lg = new LiquidGlassAddin.Connect();
            lg.InsertWithApp(app);
            PumpIdle(600);
            lg.ShowPaneWithApp(app);
            PumpIdle(2000);
            ShotWindow(app, "e1-pane");

            if (work != IntPtr.Zero)
            {
                Say("== 把 PowerPoint 的窗格内容抬到我们上面（模拟它自己抢 z 序）==");
                SetWindowPos(work, IntPtr.Zero, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010);
                PumpIdle(300);
                ShotWindow(app, "e2-covered");
                PumpIdle(1500);
                ShotWindow(app, "e3-restored");
            }
            return 0;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] private static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);

        private static string MatOf(dynamic slide)
        {
            try
            {
                for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                {
                    dynamic s = slide.Shapes[i];
                    if (Convert.ToString(s.Name) != "LiquidGlass") continue;
                    string raw = Convert.ToString(s.Tags["LG_Data"]);
                    int k = raw.IndexOf("\"material\"");
                    if (k < 0) return "?";
                    int q1 = raw.IndexOf('"', k + 11);
                    int q2 = raw.IndexOf('"', q1 + 1);
                    return raw.Substring(q1 + 1, q2 - q1 - 1);
                }
            }
            catch { }
            return "-";
        }

        private static int Preset2(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(800);
            Say("apply: shapes=" + slide.Shapes.Count + " mat=" + MatOf(slide));
            Shot(slide, "s1-apply");

            Say("== 选中玻璃，换预设（应原地换，不新增形状）==");
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if (Convert.ToString(slide.Shapes[i].Name) == "LiquidGlass") { slide.Shapes[i].Select(); break; }
            PumpIdle(400);
            Say("  " + c.ApplyPresetWithApp(app, "磨砂玻璃"));
            PumpIdle(2500);
            Say("  after: shapes=" + slide.Shapes.Count + " mat=" + MatOf(slide));
            Shot(slide, "s2-glass-preset");

            Say("== 选中普通形状（玻璃下面那个矩形），换预设 ==");
            slide.Shapes[2].Select();
            PumpIdle(400);
            Say("  " + c.ApplyPresetWithApp(app, "冰晶"));
            PumpIdle(2500);
            Say("  after: shapes=" + slide.Shapes.Count + " mat=" + MatOf(slide));
            Shot(slide, "s3-shape-preset");

            Say("== 读/改数值 ==");
            Say("  bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            Say("  set 40 -> " + c.SetParamWithApp(app, "LGE_bezel", "40"));
            for (int i = 0; i < 20; i++)
            {
                string m = c.PumpLiveWithApp();
                if (!string.IsNullOrEmpty(m)) Say("  pump: " + m);
                PumpIdle(150);
            }
            Say("  now bezel=" + c.GetParamWithApp(app, "LGE_bezel") + " mat=" + MatOf(slide));
            Shot(slide, "s4-param");
            return 0;
        }

        /// <summary>回归：平滑圆角矩形 / 换预设不掉层级 / −+ 微调。</summary>
        private static int Fix1(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            dynamic rr = slide.Shapes.AddShape(5, 260, 150, 440, 240);   // 圆角矩形
            rr.Name = "RoundRect";
            rr.Fill.ForeColor.RGB = 0x2B1E1B; rr.Line.Visible = 0;
            rr.TextFrame.TextRange.Text = "Smooth";
            rr.TextFrame.TextRange.Font.Size = 30;
            rr.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            rr.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1200);
            Say("apply: shapes=" + slide.Shapes.Count + " mat=" + MatOf(slide));
            Shot(slide, "x1-smooth-rect");

            dynamic g = FindGlass(slide);
            g.ZOrder(0);                       // 置于顶层
            PumpIdle(400);
            int z0 = (int)g.ZOrderPosition;
            Say("bring-to-front: z=" + z0 + " count=" + slide.Shapes.Count);

            Say("== 选中玻璃换预设（层级不能掉）==");
            g.Select();
            PumpIdle(300);
            Say("  " + c.ApplyPresetWithApp(app, "冰晶"));
            PumpIdle(4000);
            dynamic g2 = FindGlass(slide);
            Say("  mat=" + MatOf(slide) + " glass z=" + (int)g2.ZOrderPosition + " card z=" + (int)rr.ZOrderPosition +
                "  count=" + slide.Shapes.Count + "  [应：玻璃贴着形状下面一层，且仍在最上面]");
            Shot(slide, "x2-preset-z");

            Say("== 拖一下玻璃（自动重渲染后层级不能掉）==");
            g2.Select();
            PumpIdle(300);
            g2.Left = (float)g2.Left + 30;
            g2.Top = (float)g2.Top + 20;
            PumpIdle(5000);
            dynamic g3 = FindGlass(slide);
            Say("  glass z=" + (int)g3.ZOrderPosition + " card z=" + (int)rr.ZOrderPosition +
                " left=" + Math.Round((double)g3.Left) + "  [应：换预设前后 z 不变]");
            Shot(slide, "x3-move-z");

            Say("== − / + 微调 ==");
            Say("  bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            Say("  set 40 -> " + c.SetParamWithApp(app, "LGE_bezel", "40"));
            PumpLive(c, 16);
            Say("  now bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            Say("  + -> " + c.NudgeWithApp(app, "LGNudgePlus"));
            PumpLive(c, 16);
            Say("  now bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            Say("  − -> " + c.NudgeWithApp(app, "LGNudgeMinus"));
            PumpLive(c, 16);
            Say("  now bezel=" + c.GetParamWithApp(app, "LGE_bezel") + " mat=" + MatOf(slide));
            Shot(slide, "x4-nudge");
            return 0;
        }

        private static void PumpLive(LiquidGlassAddin.Connect c, int n)
        {
            for (int i = 0; i < n; i++)
            {
                string m = c.PumpLiveWithApp();
                if (!string.IsNullOrEmpty(m)) Say("  pump: " + m);
                PumpIdle(150);
            }
        }

        /* ---- 材质菜单的勾选：用 UIA 真点一次，再读 ToggleState ---- */

        private static AutomationElement FindTab(IntPtr h)
        {
            for (int i = 0; i < 12; i++)
            {
                try
                {
                    var win = AutomationElement.FromHandle(h);
                    var tabs = win.FindAll(TreeScope.Descendants,
                        new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem));
                    foreach (AutomationElement t2 in tabs)
                        if (Convert.ToString(t2.Current.Name).Contains("液态"))
                        {
                            try { ((SelectionItemPattern)t2.GetCurrentPattern(SelectionItemPattern.Pattern)).Select(); } catch { }
                            return t2;
                        }
                }
                catch { }
                Thread.Sleep(900);
            }
            return null;
        }

        private static void DumpMat(AutomationElement menu, string tag)
        {
            var kids = menu.FindAll(TreeScope.Descendants, Condition.TrueCondition);
            foreach (AutomationElement e in kids)
            {
                string n = Convert.ToString(e.Current.Name);
                if (string.IsNullOrEmpty(n)) continue;
                object pat;
                if (e.TryGetCurrentPattern(TogglePattern.Pattern, out pat))
                {
                    var st = ((TogglePattern)pat).Current.ToggleState;
                    Say("   [" + tag + "] " + n + " -> " + st + (st == ToggleState.On ? "  <<< 勾" : ""));
                }
                else Say("   [" + tag + "] " + n + " -> (no toggle) " + e.Current.ControlType.ProgrammaticName);
            }
        }

        /// <summary>菜单项（toggleButton）只能用 Toggle 点。</summary>
        private static bool Click(AutomationElement e)
        {
            object p;
            if (e.TryGetCurrentPattern(TogglePattern.Pattern, out p)) { ((TogglePattern)p).Toggle(); return true; }
            if (e.TryGetCurrentPattern(InvokePattern.Pattern, out p)) { ((InvokePattern)p).Invoke(); return true; }
            if (e.TryGetCurrentPattern(SelectionItemPattern.Pattern, out p)) { ((SelectionItemPattern)p).Select(); return true; }
            return false;
        }

        /// <summary>把菜单展开，并等到能读到条目为止（UIA 有时第一次 Expand 不生效）。</summary>
        private static void OpenMenu(ExpandCollapsePattern ec, AutomationElement menu)
        {
            for (int i = 0; i < 6; i++)
            {
                try
                {
                    if (ec.Current.ExpandCollapseState != ExpandCollapseState.Expanded) ec.Expand();
                }
                catch { }
                PumpIdle(700);
                int n = menu.FindAll(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.MenuItem)).Count;
                if (n > 2) return;
                Say("  (菜单还没出来 " + i + ")");
            }
        }

        /// <summary>菜单里某一项在屏幕上的位置（必须在菜单展开时取，收起后元素就失效了）。</summary>
        private static bool ItemPos(AutomationElement menu, string name, out int x, out int y)
        {
            x = y = 0;
            try
            {
                var items = menu.FindAll(TreeScope.Descendants, Condition.TrueCondition);
                foreach (AutomationElement e in items)
                {
                    if (!Convert.ToString(e.Current.Name).Contains(name)) continue;
                    var r = e.Current.BoundingRectangle;
                    if (r.Width < 1 || r.Height < 1) continue;
                    Say("   [" + name + "] rect=" + (int)r.Left + "," + (int)r.Top + " " + (int)r.Width + "x" + (int)r.Height);
                    x = (int)(r.Left + r.Width / 2);
                    y = (int)(r.Top + r.Height / 2);
                    return true;
                }
            }
            catch (Exception ex) { Say("   ItemPos " + ex.Message); }
            return false;
        }

        /// <summary>真鼠标点击（UIA 的 Toggle 不会触发功能区的 onAction）。</summary>
        private static void MouseClick(int x, int y)
        {
            SetCursorPos(x, y);
            Thread.Sleep(150);
            mouse_event(0x0002, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(70);
            mouse_event(0x0004, 0, 0, 0, UIntPtr.Zero);
        }

        private static string SelInfo(dynamic app)
        {
            try
            {
                dynamic sel = app.ActiveWindow.Selection;
                return "type=" + sel.Type + " n=" + sel.ShapeRange.Count;
            }
            catch (Exception ex) { return "sel EX " + ex.Message; }
        }

        private static readonly string[] MatNames = { "标准玻璃", "磨砂玻璃", "水晶高透", "烟熏深色", "胶囊按钮", "白雾面板", "冰晶", "液态金属", "玻璃砖" };

        private static void DumpToggles(IntPtr h, string tag)
        {
            var root = AutomationElement.FromHandle(h);
            foreach (var name in MatNames)
            {
                AutomationElement el = null;
                foreach (AutomationElement e in root.FindAll(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.NameProperty, name)))
                {
                    object tp;
                    if (e.TryGetCurrentPattern(TogglePattern.Pattern, out tp)) { el = e; break; }
                }
                if (el == null) { Say("   [" + tag + "] " + name + " 找不到"); continue; }
                object p2;
                var st = el.TryGetCurrentPattern(TogglePattern.Pattern, out p2)
                    ? ((TogglePattern)p2).Current.ToggleState.ToString() : "?";
                Say("   [" + tag + "] " + name + " -> " + st + (st == "On" ? "  <<< 勾" : ""));
            }
        }

        /// <summary>作用域：玻璃只折射"它那一层之下"的图层，中间形状不该浮在玻璃上。</summary>
        private static int Scope(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            // 夹在背景和卡片之间的装饰形状（会被玻璃罩住一半）
            dynamic deco = slide.Shapes.AddShape(1, 300, 120, 90, 200);
            deco.Name = "Deco";
            deco.Fill.ForeColor.RGB = 0x0000FF;
            deco.Line.Visible = 0;

            dynamic rr = slide.Shapes.AddShape(5, 260, 150, 440, 240);
            rr.Name = "Card";
            rr.Fill.ForeColor.RGB = 0x2B1E1B; rr.Line.Visible = 0;
            rr.TextFrame.TextRange.Text = "SCOPE";
            rr.TextFrame.TextRange.Font.Size = 30;
            rr.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            rr.Select();
            Say("before: deco z=" + deco.ZOrderPosition + " card z=" + rr.ZOrderPosition);

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1500);

            dynamic g = FindGlass(slide);
            Say("after apply: glass z=" + g.ZOrderPosition + " card z=" + rr.ZOrderPosition + " deco z=" + deco.ZOrderPosition);
            Say("  期望：deco < glass < card（deco 被折进玻璃，card 的文字在玻璃上）");
            Shot(slide, "y1-scope");

            Say("== 换预设后层级应保持 ==");
            g.Select(); PumpIdle(300);
            Say("  " + c.ApplyPresetWithApp(app, "磨砂玻璃"));
            PumpIdle(5000);
            dynamic g2 = FindGlass(slide);
            Say("  glass z=" + g2.ZOrderPosition + " card z=" + rr.ZOrderPosition + " deco z=" + deco.ZOrderPosition);
            Shot(slide, "y2-scope-frost");

            Say("== 把装饰形状移到玻璃上面（后置顶层），再更新 ==");
            deco.ZOrder(0);
            PumpIdle(300);
            g2.Select(); PumpIdle(200);
            Say("  " + c.ApplyPresetWithApp(app, "冰晶"));
            PumpIdle(5000);
            dynamic g3 = FindGlass(slide);
            Say("  glass z=" + g3.ZOrderPosition + " card z=" + rr.ZOrderPosition + " deco z=" + deco.ZOrderPosition);
            Say("  期望：deco 在最上（不被折射），glass 仍在 card 下面");
            Shot(slide, "y3-scope-deco-top");
            return 0;
        }

        /// <summary>真鼠标点参数框右边的 +，看数值会不会涨。</summary>
        private static int StepUi(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();
            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1500);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }
            ShowWindow(h, 9); Thread.Sleep(300);
            MoveWindow(h, 0, 0, 1600, 1000, true);
            SetForegroundWindow(h); PumpIdle(900);
            var tab = FindTab(h);
            Say("tab=" + (tab != null));
            if (tab == null) return 2;
            PumpIdle(1200);
            FindGlass(slide).Select(); PumpIdle(500);

            Say("bezel 点之前 = " + c.GetParamWithApp(app, "LGE_bezel"));
            Say("直接调 + -> " + c.StepWithApp(app, "bezel", 1));
            Say("  bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            Say("直接调 + -> " + c.StepWithApp(app, "bezel", 1));
            Say("  bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            Say("直接调 − -> " + c.StepWithApp(app, "bezel", -1));
            Say("  bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            PumpLive(c, 12);
            Say("  贴图后 bezel=" + c.GetParamWithApp(app, "LGE_bezel"));
            var root = AutomationElement.FromHandle(h);
            var pluses = root.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, "+"));
            Say("+ 按钮个数 = " + pluses.Count);
            AutomationElement first = null;
            foreach (AutomationElement e in pluses)
            {
                var r = e.Current.BoundingRectangle;
                if (r.Width < 1) continue;
                Say("   + at " + (int)r.Left + "," + (int)r.Top + " " + (int)r.Width + "x" + (int)r.Height);
                if (first == null) first = e;
            }
            if (first == null) { Say("找不到 + 按钮"); return 3; }
            var rc = first.Current.BoundingRectangle;
            int x = (int)(rc.Left + rc.Width / 2), y = (int)(rc.Top + rc.Height / 2);
            MouseClick(x, y);
            PumpIdle(2500);
            PumpLive(c, 10);
            Say("bezel 点 + 后 = " + c.GetParamWithApp(app, "LGE_bezel"));

            var minus = root.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, "−"));
            AutomationElement mfirst = null;
            foreach (AutomationElement e in minus) { if (e.Current.BoundingRectangle.Width > 1) { mfirst = e; break; } }
            if (mfirst != null)
            {
                var r2 = mfirst.Current.BoundingRectangle;
                MouseClick((int)(r2.Left + r2.Width / 2), (int)(r2.Top + r2.Height / 2));
                PumpIdle(2500);
                PumpLive(c, 10);
                Say("bezel 点 − 后 = " + c.GetParamWithApp(app, "LGE_bezel"));
            }
            else Say("找不到 − 按钮（名称可能是别的字符）");
            return 0;
        }

        /// <summary>应用之后再往玻璃下面插形状，玻璃应自动重截背景把它折进去。</summary>
        /* 复制粘贴：玻璃图片的 Tag 会跟着复制，tid 仍指着原件 —— 以前两张玻璃抢一个形状，
           互相把对方拖到一处，看着像"复制出一堆但只渲染一张"。 */
        private static int CopyTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            dynamic card = slide.Shapes.AddShape(5, 200, 130, 320, 180);
            card.Name = "Card";
            card.Fill.ForeColor.RGB = 0x2B1E1B; card.Line.Visible = 0;
            card.TextFrame.TextRange.Text = "COPY";
            card.TextFrame.TextRange.Font.Size = 28;
            card.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            card.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1200);

            dynamic g0 = FindGlass(slide);
            Say("apply: glass id=" + (int)g0.Id + " tid=" + TidOf(g0) + " card=(" +
                card.Left + "," + card.Top + ") shapes=" + slide.Shapes.Count);

            /* --- 场景 1：玻璃 + 形状一起复制（Ctrl+C / Ctrl+V） --- */
            Say("");
            Say("== 场景1：玻璃和形状一起复制粘贴 ==");
            int cid = (int)card.Id, gid = (int)g0.Id;
            slide.Shapes.Range(new object[] { IndexOf(slide, gid), IndexOf(slide, cid) }).Copy();
            dynamic pasted = slide.Shapes.Paste();
            Say("  粘贴出 " + pasted.Count + " 个形状");
            for (int i = 0; i < 160; i++) PumpIdle(150);      // 让 watch 跑几轮
            PumpIdle(6000);                                  // 等自动重渲染贴回去

            DumpGlasses(slide, "  之后");

            /* 断言：形状位置有没有被拽走 */
            Say("  原形状现在在 (" + card.Left + "," + card.Top + ")  期望 (200,130)");
            // 手动「更新」一次：验证换绑后的玻璃能按自己的位置正确重渲染
            c.UpdateWithApp(app);
            PumpIdle(1500);
            DumpGlasses(slide, "  更新后");
            Shot(slide, "c1-copy-with-shape");

            /* --- 场景 2：只复制玻璃 --- */
            Say("");
            Say("== 场景2：只复制玻璃图片（形状不跟） ==");
            dynamic gA = FindGlass(slide);
            int before = (int)slide.Shapes.Count;
            gA.Copy();
            slide.Shapes.Paste();
            for (int i = 0; i < 160; i++) PumpIdle(150);
            PumpIdle(6000);
            Say("  形状数 " + before + " -> " + slide.Shapes.Count);
            DumpGlasses(slide, "  之后");
            Say("  原形状现在在 (" + card.Left + "," + card.Top + ")  期望 (200,130)");
            Shot(slide, "c2-copy-glass-only");
            return 0;
        }

        /* 叠放：上面那块玻璃应该把下面那块折进去，而不是直接透视到背景 */


        /* 录制动画的设置面板长什么样：截个图看控件有没有排歪 */
        private static int AnimUi()
        {
            var f = new LiquidGlassAddin.AnimForm();
            f.StartPosition = FormStartPosition.Manual;
            f.Location = new Point(120, 80);
            f.Shown += (s, e) =>
            {
                var t = new System.Windows.Forms.Timer { Interval = 900 };
                t.Tick += (s2, e2) =>
                {
                    t.Stop();
                    try
                    {
                        // 屏幕可能锁着，CopyFromScreen 抓不到东西：直接让窗口自己画到 bitmap
                        using (var bmp = new Bitmap(f.Width, f.Height))
                        {
                            f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
                            bmp.Save(Path.Combine(_out, "anim-ui.png"), ImageFormat.Png);
                        }
                        Say("   面板截图 " + f.Width + "x" + f.Height);
                    }
                    catch (Exception ex) { Say("   截图失败: " + ex.Message); }
                    f.Close();
                };
                t.Start();
            };
            Application.Run(f);
            return 0;
        }

        /* 动画录制：应用玻璃 → 录制一段右移+旋转 → 检查视频形状与文件 */
        private static int AnimTest(dynamic app)
        {
            var c = new LiquidGlassAddin.Connect();
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            dynamic card = slide.Shapes.AddShape(5, 200, 140, 420, 240);
            card.Name = "Card";
            card.Fill.ForeColor.RGB = 0x1B2B6B; card.Line.Visible = 0;
            card.TextFrame.TextRange.Text = "Liquid Glass";
            card.TextFrame.TextRange.Font.Size = 28;
            card.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            card.Select();

            c.InsertWithApp(app);
            PumpIdle(1600);

            dynamic g = FindGlass(slide);
            if (g == null) { Say("!! 没有玻璃"); return 2; }
            Say("玻璃 id=" + (int)g.Id + "  形状总数=" + (int)slide.Shapes.Count);
            SelectById(slide, (int)g.Id);
            PumpIdle(300);

            Say("== 录制：右移 40% / 旋转 12° / 2.0 秒 / 缓入缓出 ==");
            var sw = Stopwatch.StartNew();
            string r = c.RecordAnimWithApp(app, "right", 40, 12, 2.0, "inout", 1.0, true);
            Say("   " + sw.ElapsedMilliseconds + "ms  " + r);

            Say("== 录制后形状表 ==");
            int videos = 0;
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s2 = slide.Shapes[i];
                string extra = "";
                try
                {
                    if ((int)s2.Type == 16)
                    {
                        videos++;
                        extra = " [媒体] " + ((double)s2.Width).ToString("0.0") + "x" + ((double)s2.Height).ToString("0.0")
                              + " @" + ((double)s2.Left).ToString("0.0") + "," + ((double)s2.Top).ToString("0.0");
                    }
                }
                catch { }
                Say("   z=" + i + " " + s2.Name + " id=" + s2.Id + " vis=" + s2.Visible + extra);
            }
            Say("   媒体形状数=" + videos + "（期望 1）");

            Shot(slide, "anim-1");
            Say("截图 out\\pane\\anim-1.png");

            // 等 watch 跑几拍：原玻璃必须仍然隐藏（否则它会被重渲染成可见的图）
            Say("== 等 5 秒，看隐藏状态会不会被 watch 撤销 ==");
            PumpIdle(5000);
            dynamic g2 = FindGlass(slide);
            Say("   原玻璃 vis=" + (g2 == null ? "(已删)" : g2.Visible.ToString()) + "（期望 0）");
            Say("   形状总数=" + (int)slide.Shapes.Count);
            bool hiddenOk = g2 == null || (int)g2.Visible == 0;
            return (videos == 1 && hiddenOk) ? 0 : 3;
        }

        private static int StackTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            dynamic under = slide.Shapes.AddShape(5, 180, 120, 320, 200);
            under.Name = "Under";
            under.Fill.ForeColor.RGB = 0x1B2B6B; under.Line.Visible = 0;
            under.TextFrame.TextRange.Text = "UNDER";
            under.TextFrame.TextRange.Font.Size = 28;
            under.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            under.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1200);
            Say("下层玻璃: " + (int)FindGlass(slide).Id +
                "  under Visible=" + under.Visible + " fillTrans=" + under.Fill.Transparency);

            dynamic over = slide.Shapes.AddShape(5, 380, 200, 320, 200);
            over.Name = "Over";
            over.Fill.ForeColor.RGB = 0x6B1B2B; over.Line.Visible = 0;
            // 故意不给文字：验证"应用后形状仍可点、可打字"（全透明填充而不是隐藏）
            over.Select();

            Say("== 在已有玻璃上面再应用一块 ==");
            c.InsertWithApp(app);
            PumpIdle(1500);
            Say("  over Visible=" + over.Visible + " fillTrans=" + over.Fill.Transparency);

            Say("  形状总数=" + slide.Shapes.Count);
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic sh = slide.Shapes[i];
                Say("   z=" + i + " " + sh.Name + " id=" + sh.Id + " vis=" + sh.Visible);
            }
            DumpGlasses(slide, "  玻璃");

            // 层级：形状上移/下移一层，玻璃要跟着走（否则"玻璃的层级挪不动"）
            Say("== 层级跟随 ==");
            int gid = (int)FindGlass(slide).Id;
            Say("  起始: Under z=" + ZPosByName(slide, "Under") + " glass z=" + ZPos(slide, gid));
            SelectById(slide, gid);                // 先选中下面那对玻璃
            PumpIdle(400);
            c.ZWithApp(app, +1);                   // 点「上移一层」
            PumpIdle(2500);
            DumpAll(slide, "  上移后");
            Say("  Under 上移后: Under z=" + ZPosByName(slide, "Under") + " glass z=" + ZPos(slide, gid) +
                "（期望 glass = Under - 1）");
            SelectById(slide, gid);
            PumpIdle(400);
            c.ZWithApp(app, -1);                   // 点「下移一层」
            PumpIdle(2500);
            DumpAll(slide, "  下移后");
            Say("  Under 下移后: Under z=" + ZPosByName(slide, "Under") + " glass z=" + ZPos(slide, gid));
            Say("  形状总数=" + slide.Shapes.Count);

            Shot(slide, "s1-stack");
            return 0;
        }

        private static string FillTypeOf(dynamic slide, string name)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic sh = slide.Shapes[i];
                if (Convert.ToString(sh.Name) != name) continue;
                try { return Convert.ToString(sh.Fill.Type); } catch { return "?"; }
            }
            return "无";
        }

        private static void DumpAll(dynamic slide, string tag)
        {
            Say(tag + " 形状数=" + slide.Shapes.Count);
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic sh = slide.Shapes[i];
                Say("   z=" + i + " " + sh.Name + " id=" + sh.Id + " L=" + Math.Round((double)sh.Left) + " T=" + Math.Round((double)sh.Top));
            }
        }

        private static int ZPosByName(dynamic slide, string name)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if (Convert.ToString(slide.Shapes[i].Name) == name) return i;
            return 0;
        }

        private static void ZByName(dynamic slide, string name, int cmd)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if (Convert.ToString(slide.Shapes[i].Name) == name) { slide.Shapes[i].ZOrder(cmd); return; }
        }

        private static int ZPos(dynamic slide, int id)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if ((int)slide.Shapes[i].Id == id) return i;
            return 0;
        }

        /* 选中解析：改参数不能改到"前一块玻璃"上；给第二个形状应用必须真的多出一块 */
        private static int SelTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();

            dynamic a = slide.Shapes.AddShape(5, 110, 110, 320, 200);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "AAA";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(1800);

            int ga = GlassIdAt(slide, 1);
            string tagA0 = TagOf(slide, ga);
            Say("① 应用第一块后  " + c.ProbeWithApp(app));
            Say("   glassA id=" + ga + "  tag=" + Short(tagA0));

            dynamic b = slide.Shapes.AddShape(5, 520, 250, 320, 200);
            b.Name = "B"; b.Fill.ForeColor.RGB = 0x6B1B2B; b.Line.Visible = 0;
            b.TextFrame.TextRange.Text = "BBB";
            b.Select();
            PumpIdle(500);
            Say("② 选中新形状 B  " + c.ProbeWithApp(app));

            Say("③ 改弧边宽度    " + c.SetParamWithApp(app, "bezel", 80));
            PumpIdle(800);
            Say("   glassA 的参数被改了吗: " + (TagOf(slide, ga) != tagA0));

            c.InsertWithApp(app);
            PumpIdle(2500);
            Say("④ 给 B 应用玻璃  " + c.ProbeWithApp(app));
            DumpGlasses(slide, "   ");
            string tagA1 = TagOf(slide, ga);
            Say("   第一块 glassA 参数被顺带改了吗: " + (tagA1 != tagA0));

            int gb = GlassIdAt(slide, 2);
            if (gb == 0) { Say("   !! 第二块玻璃没出现"); Shot(slide, "sel-final"); return 1; }
            string tagB0 = TagOf(slide, gb);
            Say("⑤ 第二块 glassB id=" + gb + "  tag=" + Short(tagB0));

            SelectById(slide, gb);
            PumpIdle(400);
            Say("⑥ 选中第二块玻璃 " + c.ProbeWithApp(app));
            Say("⑦ 再改弧边宽度   " + c.SetParamWithApp(app, "bezel", 20));
            PumpIdle(1500);
            Say("   glassB 变=" + (TagOf(slide, gb) != tagB0) + "  glassA 变=" + (TagOf(slide, ga) != tagA1));

            // 玻璃选中状态下再点一次「应用玻璃」：不能凭空多插一张卡片
            int before = (int)slide.Shapes.Count;
            c.InsertWithApp(app);
            PumpIdle(2000);
            Say("⑧ 选中玻璃再点应用：形状数 " + before + " -> " + slide.Shapes.Count);
            DumpGlasses(slide, "   ");

            // ⑨ 多选两个形状一起应用
            dynamic e1 = slide.Shapes.AddShape(5, 120, 420, 200, 100);
            e1.Name = "E"; e1.Fill.ForeColor.RGB = 0x224466; e1.Line.Visible = 0;
            dynamic e2 = slide.Shapes.AddShape(5, 380, 420, 200, 100);
            e2.Name = "F"; e2.Fill.ForeColor.RGB = 0x446622; e2.Line.Visible = 0;
            slide.Shapes.Range(new object[] { IndexOf(slide, (int)e1.Id), IndexOf(slide, (int)e2.Id) }).Select();
            PumpIdle(400);
            int n0 = CountGlass(slide);
            Say("⑨ 多选两个形状 玻璃数=" + n0);
            c.InsertWithApp(app);
            PumpIdle(2500);
            Say("   应用后 玻璃数=" + CountGlass(slide) + "（期望 +2）");
            DumpGlasses(slide, "   ");

            Shot(slide, "sel-final");
            return 0;
        }

        /* 生命周期：删玻璃、删形状、复制整页 —— 这三种"非正常路径"现在是什么表现 */
        private static int LifeTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 200, 150, 360, 220);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "LIFE";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(1800);
            int g = GlassIdAt(slide, 1);
            Say("① 应用后   shapeA vis=" + a.Visible + " fillTr=" + a.Fill.Transparency + " 玻璃=" + g + " 数=" + CountGlass(slide));

            // ② 用户直接按 Del 删玻璃
            SelectById(slide, g);
            app.ActiveWindow.Selection.Delete();
            PumpIdle(2600);
            Say("② 删掉玻璃 shapeA vis=" + a.Visible + " fillTr=" + a.Fill.Transparency +
                " 玻璃数=" + CountGlass(slide) + "（期望：形状恢复可见）");

            // ②b 无文字形状：删掉玻璃后不能留下"看不见但点得到"的幽灵
            dynamic nb = slide.Shapes.AddShape(5, 560, 80, 240, 140);
            nb.Name = "NoText"; nb.Fill.ForeColor.RGB = 0x2B6B1B; nb.Line.Visible = 0;
            nb.Select();
            c.InsertWithApp(app);
            PumpIdle(1800);
            int g2 = GlassIdAt(slide, 1);
            Say("②b 无文字形状应用后 fillTr=" + nb.Fill.Transparency + " 玻璃数=" + CountGlass(slide));
            SelectById(slide, g2);
            app.ActiveWindow.Selection.Delete();
            PumpIdle(3000);
            Say("   删掉玻璃后 fillTr=" + nb.Fill.Transparency + "（期望 0 = 恢复可见） 玻璃数=" + CountGlass(slide));
            try { nb.Delete(); } catch { }

            // ③ 删形状、留玻璃
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(1800);
            g = GlassIdAt(slide, 1);
            Say("   重新应用后 玻璃数=" + CountGlass(slide) + " g=" + g);
            a.Delete();
            PumpIdle(2200);
            Say("③ 删掉形状 玻璃数=" + CountGlass(slide) + " tag=" + Short(TagOf(slide, g)));
            c.UpdateWithApp(app);
            PumpIdle(2200);
            Say("   点「更新」后 玻璃数=" + CountGlass(slide) + " 可见=" + VisOf(slide, g));

            // ④ 复制整页（先做一块"有目标"的正常玻璃）
            dynamic d = slide.Shapes.AddShape(5, 120, 120, 300, 180);
            d.Name = "D"; d.Fill.ForeColor.RGB = 0x6B4B1B; d.Line.Visible = 0;
            d.TextFrame.TextRange.Text = "DUP";
            d.Select();
            c.InsertWithApp(app);
            PumpIdle(1800);
            Say("   准备复制页：玻璃数=" + CountGlass(slide) + " tag=" + Short(TagOf(slide, GlassIdAt(slide, 1))));

            dynamic s1 = pres.Slides[1];
            s1.Duplicate();
            PumpIdle(2600);
            dynamic s2 = pres.Slides[2];
            Say("④ 复制页 玻璃数=" + CountGlass(s2) + " tag=" + Short(TagOf(s2, GlassIdAt(s2, 1))));
            // 在新页上挪一下形状，玻璃应该跟着走（说明 tid 被认回到新页的形状上了）
            try
            {
                dynamic dd = null;
                for (int i = 1; i <= (int)s2.Shapes.Count; i++)
                    if (Convert.ToString(s2.Shapes[i].Name) == "D") dd = s2.Shapes[i];
                if (dd != null)
                {
                    // 新页上可能不止一块玻璃（还有上一轮留下的静态图），挑 tid 对得上 D 的那块
                    int gid2 = 0;
                    for (int i = 1; i <= (int)s2.Shapes.Count; i++)
                    {
                        dynamic s3 = s2.Shapes[i];
                        if (Convert.ToString(s3.Name) != "LiquidGlass") continue;
                        if (TidOf((int)s3.Id, s2) == (int)dd.Id) { gid2 = (int)s3.Id; break; }
                    }
                    Say("   D 对应的玻璃=" + gid2);
                    if (gid2 == 0) { Say("   !! 新页玻璃没认回形状"); return 1; }
                    double gL0 = 0;
                    for (int i = 1; i <= (int)s2.Shapes.Count; i++)
                        if ((int)s2.Shapes[i].Id == gid2) gL0 = (double)s2.Shapes[i].Left;
                    Say("   s2 上 D 的 id=" + dd.Id + "  玻璃 tid=" + TidOf(GlassIdAt(s2, 1), s2));
                    dd.Left = (float)((double)dd.Left + 120);
                    app.ActiveWindow.View.GotoSlide(2);
                    PumpIdle(300);
                    Say("   当前页=" + app.ActiveWindow.View.Slide.SlideIndex);
                    PumpIdle(2500);
                    double gL1 = 0;
                    for (int i = 1; i <= (int)s2.Shapes.Count; i++)
                        if ((int)s2.Shapes[i].Id == gid2) gL1 = (double)s2.Shapes[i].Left;
                    Say("   挪形状 +120pt 后玻璃位移=" + Math.Round(gL1 - gL0, 1) + "（期望 ≈120，说明已认回新页形状）");
                }
            }
            catch (Exception ex) { Say("   挪形状失败 " + ex.Message); }

            // ⑤ tid 失效（模拟撤销重做 / 别处粘贴导致的 id 变化）→ 应该按位置认回来
            try
            {
                app.ActiveWindow.View.GotoSlide(1);
                PumpIdle(300);
                int gd = 0;
                for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                {
                    dynamic s3 = slide.Shapes[i];
                    if (Convert.ToString(s3.Name) != "LiquidGlass") continue;
                    if (TidOf((int)s3.Id, slide) > 0) gd = (int)s3.Id;
                }
                string raw = TagOf(slide, gd);
                string bad = raw.Replace("\"tid\":" + TidOf(gd, slide), "\"tid\":99999");
                for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                {
                    if ((int)slide.Shapes[i].Id != gd) continue;
                    slide.Shapes[i].Tags.Delete("LG_Data");
                    slide.Shapes[i].Tags.Add("LG_Data", bad);
                }
                Say("⑤ 把 tid 改成 99999 后：" + TidOf(gd, slide));
                PumpIdle(3000);
                Say("   3 秒后 tid=" + TidOf(gd, slide) + "（期望回到真实形状 id）");
            }
            catch (Exception ex) { Say("   ⑤ 失败 " + ex.Message); }

            Shot(slide, "life-s1");
            try { s2.Export(Path.Combine(_out, "life-s2.png"), "PNG", 1280, 720); } catch { }
            return 0;
        }

        private static int TidOf(int id, dynamic slide)
        {
            string t = TagOf(slide, id);
            int k = t.IndexOf("\"tid\":");
            if (k < 0) return -1;
            int e = t.IndexOfAny(new[] { ',', '}' }, k + 6);
            int v;
            return int.TryParse(t.Substring(k + 6, e - k - 6), out v) ? v : -1;
        }

        private static int CountGlass(dynamic slide)
        {
            int n = 0;
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if (Convert.ToString(slide.Shapes[i].Name) == "LiquidGlass") n++;
            return n;
        }

        private static string VisOf(dynamic slide, int id)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                if ((int)s.Id == id) { try { return Convert.ToString(s.Visible); } catch { return "?"; } }
            }
            return "已删除";
        }

        /* 拖动跟手：按住透明形状往右拖，量玻璃和形状之间的最大偏差（越小越"跟手"） */
        private static int DragTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 220, 160, 360, 220);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "DRAG";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(2000);

            int gid = GlassIdAt(slide, 1);
            Say("准备拖动: shape=(" + Math.Round((double)a.Left) + "," + Math.Round((double)a.Top) +
                ") glass=(" + Math.Round((double)slide.Shapes[IndexOf(slide, gid)].Left) + ")");

            try { app.ActiveWindow.ViewType = 1; } catch { }
            try { app.ActiveWindow.WindowState = 1; } catch { }
            try { app.ActiveWindow.Left = 0; app.ActiveWindow.Top = 0; } catch { }
            try { app.ActiveWindow.Activate(); } catch { }
            PumpIdle(800);
            Say("窗口 rect=(" + app.ActiveWindow.Left + "," + app.ActiveWindow.Top + "," +
                app.ActiveWindow.Width + "," + app.ActiveWindow.Height + ") state=" + app.ActiveWindow.WindowState);

            int cx = (int)app.ActiveWindow.PointsToScreenPixelsX((double)a.Left + (double)a.Width / 2);
            int cy = (int)app.ActiveWindow.PointsToScreenPixelsY((double)a.Top + (double)a.Height / 2);
            Say("屏幕坐标 (" + cx + "," + cy + ")");

            // 先用一次真点击选中形状，看"鼠标按下"轮询有没有把快档打开
            int px = (int)app.ActiveWindow.PointsToScreenPixelsX((double)a.Left + (double)a.Width / 2);
            int py = (int)app.ActiveWindow.PointsToScreenPixelsY((double)a.Top + (double)a.Height / 2);
            SetCursorPos(px, py);
            Thread.Sleep(120);
            mouse_event(0x0002, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(120);
            mouse_event(0x0004, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(400);

            a.Select();                      // 用户是按住那个透明形状拖的
            PumpIdle(250);
            Say("   " + c.StartFastWithApp(app));
            // 用"每 28ms 把形状往右挪 6pt"来模拟拖动（合成鼠标事件 PowerPoint 不认，
            // 但跟随逻辑看到的输入是一样的：目标位置在连续变化）
            double maxLag = 0;
            for (int i = 1; i <= 24; i++)
            {
                a.Left = (float)(220 + i * 6);
                Thread.Sleep(28);
                double sl = (double)a.Left;
                double gl = (double)slide.Shapes[IndexOf(slide, gid)].Left;
                double lag = Math.Abs((gl + 7) - sl);
                if (i > 3 && lag > maxLag) maxLag = lag;
                if (i % 6 == 0) Say("   step " + i + " shape=" + Math.Round(sl) + " glass=" + Math.Round(gl) + " lag=" + Math.Round(lag, 1));
            }
            Say("拖动中最大偏差 = " + Math.Round(maxLag, 1) + "pt（期望 < 8）");
            c.StopFastWithApp(app);
            PumpIdle(1200);
            Say("  松手后 shape 填充类型=" + FillTypeOf(slide, "A") + " 玻璃可见=" + VisOf(slide, GlassIdAt(slide, 1)));

            PumpIdle(3000);
            gid = GlassIdAt(slide, 1);
            double sl2 = (double)a.Left;
            double gl2 = (double)slide.Shapes[IndexOf(slide, gid)].Left;
            Say("松手后: shape=" + Math.Round(sl2) + " glass=" + Math.Round(gl2) + " 差=" + Math.Round(gl2 + 7 - sl2, 1) + "pt");
            Shot(slide, "drag-after");
            return 0;
        }

        /* 复现"玻璃被预览藏住 → 页面上等于没有玻璃 → 点更新/录制说没选中" */
        private static int StuckPreviewTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 240, 150, 380, 220);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "STUCK";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(2600);

            dynamic g = FindGlass(slide);
            if (g == null) { Say("!! 没生成玻璃"); return 1; }
            Say("① 正常状态: 玻璃可见=" + (int)g.Visible + "  更新=" + c.UpdateForTest());

            Say("---- ② 模拟「拖动预览没收尾」：玻璃藏起来 + 形状留下不透明图片填充 ----");
            g = FindGlass(slide);          // 上一步「更新」换过图，旧引用已失效
            if (g == null) { Say("!! 更新后玻璃没了"); return 1; }
            g.Visible = 0;
            try { g.Tags.Add("LG_Preview", "1"); } catch { }
            PumpIdle(3000);
            dynamic g2 = FindGlass(slide);
            Say("   3 秒后: 玻璃可见=" + (int)(g2 == null ? -999 : g2.Visible) +
                "  预览标记=" + Convert.ToString(g2.Tags["LG_Preview"]));
            Say("   更新=" + c.UpdateForTest() + "   录制能否认出=" + (c.RecordGlassForTest() ? "能" : "不能"));

            Say("---- ③ 老版本留下的卡死状态：玻璃藏着但没有标记，形状是不透明填充 ----");
            dynamic g3 = FindGlass(slide);
            if (g3 != null) { g3.Visible = 0; try { g3.Tags.Delete("LG_Preview"); } catch { } }
            else { Say("   !! 找不到玻璃"); return 1; }
            a.Fill.Visible = -1; a.Fill.Solid(); a.Fill.ForeColor.RGB = 0xFFFFFF; a.Fill.Transparency = 0;
            PumpIdle(3000);
            dynamic g4 = FindGlass(slide);
            Say("   3 秒后: 玻璃可见=" + (int)(g4 == null ? -999 : g4.Visible));
            Say("   更新=" + c.UpdateForTest() + "   录制能否认出=" + (c.RecordGlassForTest() ? "能" : "不能"));

            Shot(slide, "stuck-final");
            return 0;
        }

        /* 玻璃被临时隐藏（拖动预览 / 录成视频后原件）时，形状不能被"幽灵还原"成白块 */
        private static int GhostWhiteTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 240, 150, 380, 220);   // 5 = 矩形
            a.Name = "A";
            a.Fill.Solid(); a.Fill.ForeColor.RGB = 0xFFFFFF; a.Fill.Transparency = 0;  // 原来的样子：不透明白
            a.Line.Visible = 0;
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(2600);

            Say("应用后: 形状 fillVis=" + (int)a.Fill.Visible +
                " 透明度=" + Math.Round((double)a.Fill.Transparency, 2) +
                " LG_Applied=" + TagOf(slide, (int)a.Id).Length);

            Say("---- 把玻璃临时隐藏（模拟拖动预览 / 录完视频的原件），等 4 秒 ----");
            dynamic g = FindGlass(slide);
            g.Visible = 0;
            PumpIdle(4200);

            Say("隐藏 4 秒后: 形状 fillVis=" + (int)a.Fill.Visible +
                " 透明度=" + Math.Round((double)a.Fill.Transparency, 2));
            bool white = false;
            try { white = (int)a.Fill.Visible != 0 && (double)a.Fill.Transparency < 0.5; } catch { }
            Say("  变成不透明白块了吗: " + white + "   (期望 False)");

            g = FindGlass(slide);
            if (g != null) { try { g.Visible = -1; } catch { } }
            PumpIdle(1500);
            Say("恢复可见后: 形状 fillVis=" + (int)a.Fill.Visible +
                " 透明度=" + Math.Round((double)a.Fill.Transparency, 2));
            Shot(slide, "ghost-final");
            return 0;
        }

        /* 复现"点「更新」玻璃变白"：更新前后量图片平均色，同时看目标形状的填充是不是被还原了 */
        private static int UpdWhiteTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 240, 150, 380, 220);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "UPD";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(2600);

            dynamic g = FindGlass(slide);
            if (g == null) { Say("!! 没生成玻璃"); return 1; }
            Say("应用后: 玻璃 " + RectOf(g) + "  z=" + (int)g.ZOrderPosition);
            Say("       形状 fillVis=" + (int)a.Fill.Visible + " 透明度=" + Math.Round((double)a.Fill.Transparency, 1) +
                " 文字可见=" + (int)a.TextFrame.TextRange.Font.Color.RGB);
            string p1 = Path.Combine(_out, "upd_1_before.png");
            try { File.Delete(p1); } catch { }
            g.Export(p1, 2, 0, 0, 0);
            Say("       图片平均色 " + MeanColor(p1));

            Say("---- 点「更新」 ----");
            c.UpdateWithApp(app);          // 等价于点功能区那个「更新」
            PumpIdle(7000);

            dynamic g2 = FindGlass(slide);
            if (g2 == null) { Say("!! 更新后玻璃没了"); return 1; }
            Say("更新后: 玻璃 " + RectOf(g2) + "  z=" + (int)g2.ZOrderPosition);
            Say("       形状 fillVis=" + (int)a.Fill.Visible + " 透明度=" + Math.Round((double)a.Fill.Transparency, 1));
            string p2 = Path.Combine(_out, "upd_2_after.png");
            try { File.Delete(p2); } catch { }
            g2.Export(p2, 2, 0, 0, 0);
            Say("       图片平均色 " + MeanColor(p2));
            Say("       变白了吗: " + IsWhitish(p2));

            Say("---- 再点一次「更新」 ----");
            c.UpdateWithApp(app);
            PumpIdle(6000);
            dynamic g3 = FindGlass(slide);
            string p3 = Path.Combine(_out, "upd_3_again.png");
            if (g3 != null) { try { File.Delete(p3); } catch { } g3.Export(p3, 2, 0, 0, 0); Say("       图片平均色 " + MeanColor(p3)); }
            Shot(slide, "upd-final");
            return 0;
        }

        /// <summary>图片平均 RGB（含 alpha 一起报，方便看出是不是整片白/透明）。</summary>
        private static string MeanColor(string png)
        {
            try
            {
                using (var b = new Bitmap(png))
                {
                    long r = 0, gg = 0, bb = 0, al = 0, n = 0;
                    for (int y = 0; y < b.Height; y += 3)
                        for (int x = 0; x < b.Width; x += 3)
                        {
                            var c = b.GetPixel(x, y);
                            r += c.R; gg += c.G; bb += c.B; al += c.A; n++;
                        }
                    if (n == 0) return "空图";
                    return string.Format("R{0} G{1} B{2} A{3}  ({4}x{5})",
                        r / n, gg / n, bb / n, al / n, b.Width, b.Height);
                }
            }
            catch (Exception ex) { return "读不出 " + ex.Message; }
        }

        private static bool IsWhitish(string png)
        {
            try
            {
                using (var b = new Bitmap(png))
                {
                    long r = 0, gg = 0, bb = 0, n = 0;
                    for (int y = 0; y < b.Height; y += 3)
                        for (int x = 0; x < b.Width; x += 3)
                        { var c = b.GetPixel(x, y); r += c.R; gg += c.G; bb += c.B; n++; }
                    if (n == 0) return false;
                    return (r / n) > 205 && (gg / n) > 205 && (bb / n) > 205;
                }
            }
            catch { return false; }
        }

        /* 复现：选中玻璃本身后点「更新 / 录制」说"没选中玻璃"；以及直接拖玻璃时底不动 */
        private static int SelGlassTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 240, 150, 380, 220);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "SEL";
            a.Select();
            c.InsertWithApp(app);
            c.WatchWithApp(app);            // 真实安装时 watch 由 OnConnection 起，测试里得手动起
            PumpIdle(2500);

            dynamic g = FindGlass(slide);
            int gid0 = (int)g.Id;
            Say("glass id=" + gid0 + " " + RectOf(g));
            Say("tag rect=" + Field(Convert.ToString(g.Tags["LG_Data"]), "\"rect\""));
            string h0 = PicHash(g, "h0");
            string h0b = PicHash(g, "h0b");
            Say("  哈希自检（同图导两次）: " + (h0 == h0b) + "  " + h0.Substring(0, 8));
            if (h0 != h0b) { Say("  !! 导出不稳定，下面的哈希结论不可信"); h0 = h0b; }

            Say("---- ① 选中玻璃后的诊断 ----");
            g.Select();
            PumpIdle(250);
            Say(c.Diag());

            Say("---- ② 拖目标形状（用户实际抓到的是它，玻璃在下面）+140,+80 ----");
            double ax = (double)a.Left, ay = (double)a.Top;
            a.Left = (float)(ax + 140); a.Top = (float)(ay + 80);
            PumpIdle(7000);
            dynamic g2 = FindGlass(slide);
            if (g2 == null) { Say("!! 玻璃没了"); return 1; }
            Say("  glass id " + gid0 + " -> " + (int)g2.Id + "   位置 " + RectOf(g2));
            Say("  tag rect=" + Field(Convert.ToString(g2.Tags["LG_Data"]), "\"rect\""));
            string h1 = PicHash(g2, "h1");
            Say("  图片内容变了: " + (h1 != h0));
            Say("  拖完选区: sel.Type=" + (int)app.ActiveWindow.Selection.Type);

            Say("---- ③ 直接拖玻璃本身 +140,+80 ----");
            double bx = (double)g2.Left, by = (double)g2.Top;
            g2.Left = (float)(bx + 140); g2.Top = (float)(by + 80);
            PumpIdle(7000);
            dynamic g3 = FindGlass(slide);
            if (g3 == null) { Say("!! 玻璃没了"); return 1; }
            Say("  glass 位置 " + RectOf(g3) + "   目标形状 " + RectOf(a));
            Say("  tag rect=" + Field(Convert.ToString(g3.Tags["LG_Data"]), "\"rect\""));
            string h2 = PicHash(g3, "h2");
            Say("  图片内容变了: " + (h2 != h1));
            Say("  拖完选区: sel.Type=" + (int)app.ActiveWindow.Selection.Type);

            Say("---- ④ 选中玻璃后再诊断 ----");
            g3.Select();
            PumpIdle(250);
            Say(c.Diag());

            Say("---- ⑤ 选中玻璃 → 走一次「更新」 ----");
            g3.Select();
            PumpIdle(200);
            Say("  UpdateForTest: " + c.UpdateForTest());
            PumpIdle(3000);
            dynamic g4 = FindGlass(slide);
            Say("  更新后 位置 " + (g4 == null ? "无" : RectOf(g4)));
            Say("  更新后选区 sel.Type=" + (int)app.ActiveWindow.Selection.Type);

            Say("---- ⑥ 什么都不选 → 再点「更新」 ----");
            try { app.ActiveWindow.Selection.Unselect(); } catch { }
            PumpIdle(200);
            Say("  UpdateForTest(无选区): " + c.UpdateForTest());
            PumpIdle(1500);

            Say("---- ⑦ 背景缓存被删（换名另存后就是这样）→ 拖形状，看底会不会恢复 ----");
            dynamic g5 = FindGlass(slide);
            string h3 = PicHash(g5, "h3");
            foreach (var f in Directory.GetFiles(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Temp", "LiquidGlassWork"), "bgcache_*.jpg"))
            { try { File.Delete(f); Say("  删掉缓存 " + Path.GetFileName(f)); } catch { } }
            a.Left = (float)((double)a.Left - 90);
            PumpIdle(9000);
            dynamic g6 = FindGlass(slide);
            Say("  拖后 glass " + (g6 == null ? "无" : RectOf(g6)) + "  目标 " + RectOf(a));
            Say("  图片内容变了: " + (g6 != null && PicHash(g6, "h4") != h3));
            Say("  缓存已重建: " + (Directory.GetFiles(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Temp", "LiquidGlassWork"), "bgcache_*.jpg").Length > 0));

            Shot(slide, "selglass-after");
            return 0;
        }

        /// <summary>把形状导出成 PNG 算 md5：判断玻璃那张图到底有没有被重渲染。</summary>
        private static string PicHash(dynamic shape, string tag)
        {
            try
            {
                string p = Path.Combine(_out, "hash_" + tag + ".png");
                try { File.Delete(p); } catch { }
                shape.Export(p, 2, 0, 0, 0);        // 2 = ppShapeFormatPNG
                using (var md5 = System.Security.Cryptography.MD5.Create())
                using (var fs = File.OpenRead(p))
                {
                    var b = md5.ComputeHash(fs);
                    var sb = new System.Text.StringBuilder();
                    foreach (var x in b) sb.Append(x.ToString("x2"));
                    return sb.ToString();
                }
            }
            catch (Exception ex) { Say("  PicHash 失败 " + ex.Message); return "ERR"; }
        }

        /* 挪动背景图：玻璃的底必须跟着变（以前只数"下面有几个形状"，个数不变就永远不重截） */
        private static int BgMoveTest(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            dynamic bg = slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            bg.Name = "BG";

            var c = new LiquidGlassAddin.Connect();
            dynamic a = slide.Shapes.AddShape(5, 240, 150, 380, 220);
            a.Name = "A"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "BG";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(2200);

            int gid = GlassIdAt(slide, 1);
            string t0 = TagOf(slide, gid);
            Say("① 应用后 glass=" + gid + " tag=" + Short(t0));

            bg.Left = -260; bg.Top = -120;      // 把背景图挪走一大截
            PumpIdle(4000);
            string t1 = TagOf(slide, gid);
            Say("② 挪背景后 tag 变了吗: " + (t1 != t0));
            Say("   bs 字段: " + JsonField(t1, "bs"));

            Shot(slide, "bgmove-after");
            return 0;
        }

        private static string JsonField(string json, string key)
        {
            if (json == null) return "";
            int k = json.IndexOf("\"" + key + "\":");
            if (k < 0) return "";
            int e = json.IndexOfAny(new[] { ',', '}' }, k + key.Length + 3);
            return json.Substring(k, e - k);
        }

        private static int GlassIdAt(dynamic slide, int n)
        {
            int k = 0;
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                if (Convert.ToString(s.Name) != "LiquidGlass") continue;
                if (++k == n) return (int)s.Id;
            }
            return 0;
        }

        private static string TagOf(dynamic slide, int id)
        {
            if (id == 0) return "";
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                if ((int)s.Id != id) continue;
                try { return Convert.ToString(s.Tags["LG_Data"]); } catch { }
            }
            return "";
        }

        private static string Short(string s)
        {
            if (s == null) return "";
            return s.Length <= 90 ? s : s.Substring(0, 90) + "…";
        }

        private static void SelectById(dynamic slide, int id)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                if ((int)s.Id == id) { s.Select(); return; }
            }
        }

        private static int IndexOf(dynamic slide, int id)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if ((int)slide.Shapes[i].Id == id) return i;
            return 0;
        }

        private static void DumpGlasses(dynamic slide, string tag)
        {
            var tids = new System.Collections.Generic.List<int>();
            int n = 0;
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                if (Convert.ToString(s.Name) != "LiquidGlass") continue;
                n++;
                int tid = TidOf(s);
                tids.Add(tid);
                Say(tag + " glass#" + n + " id=" + s.Id + " tid=" + tid +
                    " at(" + Math.Round((double)s.Left) + "," + Math.Round((double)s.Top) + ")");
            }
            var dup = new System.Collections.Generic.HashSet<int>();
            var seen = new System.Collections.Generic.HashSet<int>();
            foreach (var t in tids) if (t != 0 && !seen.Add(t)) dup.Add(t);
            Say(tag + " 玻璃数=" + n + " 重复tid=" + (dup.Count == 0 ? "无" : string.Join(",", dup)));
        }

        private static int TidOf(dynamic glass)
        {
            try
            {
                string raw = Convert.ToString(glass.Tags["LG_Data"]);
                int k = raw.IndexOf("\"tid\":");
                if (k < 0) return -1;
                int e = raw.IndexOfAny(new char[] { ',', '}' }, k + 6);
                return int.Parse(raw.Substring(k + 6, e - k - 6));
            }
            catch { return -1; }
        }

        private static int Recap(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            dynamic rr = slide.Shapes.AddShape(5, 260, 150, 440, 240);
            rr.Name = "Card";
            rr.Fill.ForeColor.RGB = 0x2B1E1B; rr.Line.Visible = 0;
            rr.TextFrame.TextRange.Text = "LATER";
            rr.TextFrame.TextRange.Font.Size = 30;
            rr.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            rr.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1500);
            dynamic g0 = FindGlass(slide);
            int id0 = (int)g0.Id;
            Say("apply: glass id=" + id0 + " z=" + g0.ZOrderPosition + " bn=" + BnOf(g0));
            Shot(slide, "z1-recap-before");

            Say("== 现在往玻璃下面插一个红色形状（z=2），看玻璃会不会自己重截 ==");
            dynamic deco = slide.Shapes.AddShape(1, 320, 200, 120, 120);
            deco.Name = "Deco";
            deco.Fill.ForeColor.RGB = 0x0000FF; deco.Line.Visible = 0;
            deco.ZOrder(1);                       // 先送到底（在背景图下面）
            deco.ZOrder(2);                       // 再往上一格 = 背景之上、玻璃之下
            Say("  deco z=" + deco.ZOrderPosition + " glass z=" + g0.ZOrderPosition + " card z=" + rr.ZOrderPosition);

            // 等 watch 定时器发现 + 0.9s 去抖 + 重渲染
            for (int i = 0; i < 40; i++) PumpIdle(200);

            dynamic g1 = FindGlass(slide);
            Say("  重截后: glass id=" + (int)g1.Id + "（变了=重建过） z=" + g1.ZOrderPosition + " bn=" + BnOf(g1));
            Say("  deco z=" + deco.ZOrderPosition + " card z=" + rr.ZOrderPosition);
            Shot(slide, "z2-recap-after");

            Say("== 再把形状删掉，应该又自动重截一次 ==");
            deco.Delete();
            for (int i = 0; i < 40; i++) PumpIdle(200);
            dynamic g2 = FindGlass(slide);
            Say("  删除后: glass id=" + (int)g2.Id + " bn=" + BnOf(g2));
            Shot(slide, "z3-recap-del");
            return 0;
        }

        private static string BnOf(dynamic glass)
        {
            try
            {
                string raw = Convert.ToString(glass.Tags["LG_Data"]);
                int k = raw.IndexOf("\"bn\":");
                if (k < 0) return "?";
                int e = raw.IndexOf(',', k);
                return raw.Substring(k + 5, e - k - 5);
            }
            catch { return "?"; }
        }

        private static int MatCheck(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(1500);
            Say("apply: mat=" + MatOf(slide));

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }
            ShowWindow(h, 9); Thread.Sleep(300);
            MoveWindow(h, 0, 0, 1500, 980, true);
            SetForegroundWindow(h);
            PumpIdle(900);

            var tab = FindTab(h);
            Say("tab=" + (tab != null));
            if (tab == null) return 2;
            PumpIdle(1200);
            FindGlass(slide).Select();
            PumpIdle(500);
            Say("选好玻璃后 " + SelInfo(app));

            var root = AutomationElement.FromHandle(h);
            AutomationElement menu = null;
            foreach (AutomationElement el in root.FindAll(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.NameProperty, "材质")))
                if (el.Current.ControlType == ControlType.MenuItem && el.Current.BoundingRectangle.Height > 0) menu = el;
            if (menu == null) { Say("找不到材质菜单"); return 3; }
            object pat;
            if (!menu.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out pat)) { Say("no expand"); return 4; }
            var ec = (ExpandCollapsePattern)pat;

            OpenMenu(ec, menu);
            Say("== 点之前 ==");
            DumpMat(menu, "before");

            int mx, my;
            if (!ItemPos(menu, "冰晶", out mx, out my)) { Say("找不到冰晶"); return 5; }
            Say("== 真鼠标点 冰晶 (" + mx + "," + my + ") ==");
            MouseClick(mx, my);
            PumpIdle(7000);
            Say("  玻璃材质 = " + MatOf(slide));
            Say("  选区 " + SelInfo(app));
            OpenMenu(ec, menu);
            Say("== 点之后（应只有 冰晶）==");
            DumpMat(menu, "after");

            Say("== 再点一次 冰晶（不该取消）==");
            if (ItemPos(menu, "冰晶", out mx, out my)) MouseClick(mx, my);
            PumpIdle(7000);
            Say("  玻璃材质 = " + MatOf(slide));
            OpenMenu(ec, menu);
            DumpMat(menu, "again");

            Say("== 点 磨砂玻璃（换一个）==");
            if (ItemPos(menu, "磨砂玻璃", out mx, out my)) MouseClick(mx, my);
            PumpIdle(7000);
            Say("  玻璃材质 = " + MatOf(slide));
            OpenMenu(ec, menu);
            DumpMat(menu, "frost");
            try { ec.Collapse(); } catch { }
            return 0;
        }

        private static int Ribbon(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();
            Thread.Sleep(1500);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }
            Say("hwnd=" + h);

            var root = AutomationElement.FromHandle(h);
            AutomationElement tab = null;
            for (int i = 0; i < 10 && tab == null; i++)
            {
                try
                {
                    var win = AutomationElement.FromHandle(h);
                    var tabs = win.FindAll(TreeScope.Descendants,
                        new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem));
                    foreach (AutomationElement t2 in tabs)
                        if (Convert.ToString(t2.Current.Name).Contains("液态")) { tab = t2; break; }
                }
                catch (Exception ex) { Say("  uia " + ex.Message); }
                if (tab == null) { Say("  wait tab " + i); Thread.Sleep(900); }
            }
            Say("tab found=" + (tab != null));
            if (tab == null) return 2;
            try
            {
                var sel = (SelectionItemPattern)tab.GetCurrentPattern(SelectionItemPattern.Pattern);
                sel.Select();
                Say("tab selected");
            }
            catch (Exception ex) { Say("select EX " + ex.Message); }
            PumpIdle(1500);
            ShotWindow(app, "r1-tab");

            var cond = new PropertyCondition(AutomationElement.NameProperty, "材质");
            var mats = root.FindAll(TreeScope.Descendants, cond);
            Say("named 材质 count=" + mats.Count);
            AutomationElement menuBtn = null;
            foreach (AutomationElement el in mats)
            {
                var rc = el.Current.BoundingRectangle;
                Say("  " + el.Current.ControlType.ProgrammaticName + " " + rc.Width + "x" + rc.Height);
                if (el.Current.ControlType == ControlType.MenuItem && rc.Height > 0) menuBtn = el;
            }
            if (menuBtn != null)
            {
                object pat;
                if (menuBtn.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out pat))
                {
                    ((ExpandCollapsePattern)pat).Expand();
                    Say("expanded");
                    PumpIdle(900);
                    ShotWindow(app, "r2-menu");
                    var kids = menuBtn.FindAll(TreeScope.Descendants, Condition.TrueCondition);
                    int k = 0;
                    foreach (AutomationElement e2 in kids)
                    {
                        if (k++ > 14) break;
                        Say("   item: " + e2.Current.Name);
                    }
                    try { ((ExpandCollapsePattern)pat).Collapse(); } catch { }
                }
                else Say("no expand pattern");
            }
            return 0;
        }

        private static int Dock5(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();
            Thread.Sleep(1200);

            var lg = new LiquidGlassAddin.Connect();
            lg.InsertWithApp(app);
            PumpIdle(600);
            lg.ShowPaneWithApp(app);
            PumpIdle(2200);
            ShotWindow(app, "g1-pane");

            IntPtr mine = IntPtr.Zero;
            IntPtr root = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { root = p.MainWindowHandle; break; }
            EnumChildWindows(root, (w, l) =>
            {
                if (Cls(w).StartsWith("WindowsForms10.Window")) { mine = w; return false; }
                return true;
            }, IntPtr.Zero);
            Say("our pane hwnd=" + mine);
            if (mine == IntPtr.Zero) return 1;

            Say("== 模拟 PowerPoint 把我们的窗口干掉（WM_CLOSE）==");
            PostMessage(mine, 0x0010, IntPtr.Zero, IntPtr.Zero);
            PumpIdle(1200);
            ShotWindow(app, "g2-killed");
            Say("== 等 3 秒看是否自动装回来 ==");
            PumpIdle(6000);
            ShotWindow(app, "g3-back");
            return 0;
        }

        private static void ListKids(IntPtr parent, string tag)
        {
            Say("---- " + tag + " children of " + parent + " ----");
            IntPtr c = GetWindow(parent, 5);   // GW_CHILD
            int i = 0;
            while (c != IntPtr.Zero && i++ < 12)
            {
                RECT r; GetWindowRect(c, out r);
                Say(string.Format("  {0} cls={1} vis={2} rect={3},{4} {5}x{6}",
                    c, Cls(c), IsWindowVisible(c), r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top));
                c = GetWindow(c, 2);           // GW_HWNDNEXT
            }
        }

        private static int Dock3(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);
            dynamic sh = slide.Shapes.AddShape(5, 260, 160, 440, 220);
            sh.Fill.ForeColor.RGB = 0x2B1E1B; sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "Liquid Glass";
            sh.Select();
            Thread.Sleep(1200);

            Say("== 先把「选择窗格」打开（模拟上次遗留的状态）==");
            app.CommandBars.ExecuteMso("SelectionPane");
            PumpIdle(2500);

            IntPtr h = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }

            IntPtr bar = IntPtr.Zero;
            EnumChildWindows(h, (w, l) =>
            {
                if (!IsWindowVisible(w)) return true;
                if (Cls(w) != "MsoCommandBar") return true;
                var t = new System.Text.StringBuilder(128);
                GetWindowText(w, t, 128);
                if (t.ToString() == "选择") { bar = w; return false; }
                return true;
            }, IntPtr.Zero);
            Say("选择窗格 bar=" + bar);
            if (bar != IntPtr.Zero) ListKids(bar, "before attach");
            ShotWindow(app, "d1-selection-open");

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            PumpIdle(800);

            Say("== 点「参数面板」==");
            c.ShowPaneWithApp(app);
            PumpIdle(2200);
            if (bar != IntPtr.Zero) ListKids(bar, "after attach");
            ShotWindow(app, "d2-pane");
            return 0;
        }

        private static void PumpIdle(int ms)
        {
            var sw = Stopwatch.StartNew();
            while (sw.ElapsedMilliseconds < ms) { Application.DoEvents(); Thread.Sleep(25); }
        }

        private static string RectOf(dynamic s)
        {
            return string.Format("{0:F1},{1:F1} {2:F1}x{3:F1}", (double)s.Left, (double)s.Top, (double)s.Width, (double)s.Height);
        }

        private static int Capsule(dynamic app)
        {
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960;
            pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540);

            dynamic sh = slide.Shapes.AddShape(69, 120, 170, 520, 130);   // 流程图·终止（胶囊）
            sh.Name = "Pill";
            sh.Fill.ForeColor.RGB = 0x2B1E1B;
            sh.Line.Visible = 0;
            sh.TextFrame.TextRange.Text = "胶囊";
            sh.Select();

            var c = new LiquidGlassAddin.Connect();
            c.InsertWithApp(app);
            dynamic g = FindGlass(slide);
            Say("apply   target " + RectOf(sh) + "  glass " + RectOf(g) + "  tag " + Convert.ToString(g.Tags["LG_Data"]).Substring(0, 0) + Tag(g));
            Shot(slide, "c1-apply");

            Say("== 纵向拉高（120→300）==");
            sh.Height = 300; sh.Top = 90;
            PumpIdle(3200);
            g = FindGlass(slide);
            Say("resize  target " + RectOf(sh) + "  glass " + RectOf(g) + "  " + Tag(g));
            Shot(slide, "c2-tall");

            Say("== 边缘扩散拉满（bezel 18→110）==");
            c.LiveWithApp(app, "bezel", 110);
            Say("   " + Pump(c, 15000));
            Shot(slide, "c3-bezel");
            return 0;
        }

        private static string Tag(dynamic g)
        {
            string raw = Convert.ToString(g.Tags["LG_Data"]);
            return "sh=" + Field(raw, "\"sh\"") + " rr=" + Field(raw, "\"rr\"") + " pad=" + Pad(raw);
        }

        private static string Pad(string json)
        {
            int i = json.IndexOf("\"pad\"");
            if (i < 0) return "?";
            int a = json.IndexOf('[', i), b = json.IndexOf(']', a);
            return json.Substring(a, b - a + 1);
        }

        private static string Pump(LiquidGlassAddin.Connect c, int ms)
        {
            var sw = Stopwatch.StartNew();
            while (sw.ElapsedMilliseconds < ms)
            {
                Thread.Sleep(60);
                try
                {
                    string r = c.PumpLiveWithApp();
                    if (!string.IsNullOrEmpty(r)) return r;
                }
                catch (Exception ex) { return "pump ex " + ex.Message; }
            }
            return "超时（没拿到渲染结果）";
        }

        private static dynamic FindGlass(dynamic slide)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                try { if (Convert.ToString(s.Name) == "LiquidGlass") return s; } catch { }
            }
            return null;
        }

        private static void Shot(dynamic slide, string name)
        {
            string p = Path.Combine(_out, name + ".png");
            try { File.Delete(p); } catch { }
            slide.Export(p, "PNG", 1280, 720);
            Say("   截图 " + name + ".png");
        }

        private static string Field(string json, string key)
        {
            if (json == null) return "?";
            int i = json.IndexOf(key);
            if (i < 0) return "?";
            int c = json.IndexOf(':', i);
            int e = json.IndexOfAny(new[] { ',', '}' }, c);
            return json.Substring(c + 1, e - c - 1).Trim();
        }

        /// <summary>单独把参数面板跑起来截图，专门看排版。</summary>
        private static void Collect(Control root, Type t, System.Collections.Generic.List<Control> outp)
        {
            foreach (Control c in root.Controls)
            {
                if (t.IsInstanceOfType(c)) outp.Add(c);
                Collect(c, t, outp);
            }
        }

        private static void Snap(Form f, string name)
        {
            using (var bmp = new Bitmap(f.Width, f.Height))
            using (var g = Graphics.FromImage(bmp))
            {
                g.CopyFromScreen(f.Left, f.Top, 0, 0, new Size(f.Width, f.Height));
                bmp.Save(Path.Combine(_out, name + ".png"), ImageFormat.Png);
            }
            Say("   截图 " + name);
        }

        private static int PaneUi2()
        {
            var f = new LiquidGlassAddin.PaneForm
            {
                TopMost = false,
                StartPosition = FormStartPosition.Manual,
                Location = new Point(80, 40),
                Width = 340,
                Height = 900
            };
            f.Shown += (s, e) =>
            {
                var t = new System.Windows.Forms.Timer { Interval = 1000 };
                t.Tick += (s2, e2) =>
                {
                    t.Stop();
                    Snap(f, "u1-closed");

                    var combos = new System.Collections.Generic.List<Control>();
                    Collect(f, typeof(ComboBox), combos);
                    if (combos.Count > 0)
                    {
                        var cb = (ComboBox)combos[0];
                        Say("   combo items=" + cb.Items.Count + " sel=" + cb.SelectedIndex);
                        cb.DroppedDown = true;
                        Application.DoEvents();
                        Thread.Sleep(500);
                        Snap(f, "u2-dropdown");
                        cb.DroppedDown = false;
                        Application.DoEvents();
                    }

                    var bars = new System.Collections.Generic.List<Control>();
                    Collect(f, typeof(LiquidGlassAddin.GlassSlider), bars);
                    Say("   sliders=" + bars.Count);
                    if (bars.Count > 2)
                    {
                        ((LiquidGlassAddin.GlassSlider)bars[1]).Value += 25;
                        Application.DoEvents();
                        Thread.Sleep(400);
                        Snap(f, "u3-custom");
                        Say("   after change: combo sel text=" + (combos.Count > 0 ? Convert.ToString(((ComboBox)combos[0]).SelectedItem) : "?"));
                    }
                    f.Close();
                };
                t.Start();
            };
            Application.Run(f);
            return 0;
        }

        private static int PaneUi()
        {
            var f = new LiquidGlassAddin.PaneForm
            {
                TopMost = false,
                StartPosition = FormStartPosition.Manual,
                Location = new Point(80, 40),
                Width = 340,
                Height = 900
            };
            f.Shown += (s, e) =>
            {
                var t = new System.Windows.Forms.Timer { Interval = 1200 };
                t.Tick += (s2, e2) =>
                {
                    t.Stop();
                    try
                    {
                        using (var bmp = new Bitmap(f.Width, f.Height))
                        using (var g = Graphics.FromImage(bmp))
                        {
                            g.CopyFromScreen(f.Left, f.Top, 0, 0, new Size(f.Width, f.Height));
                            bmp.Save(Path.Combine(_out, "6-pane-ui.png"), ImageFormat.Png);
                        }
                        Say("   面板截图 size=" + f.Width + "x" + f.Height + " dpi=" + f.DeviceDpi + " screen=" + Screen.PrimaryScreen.Bounds + " gdi=" + (SystemInformation.PrimaryMonitorSize));
                    }
                    catch (Exception ex) { Say("   截图失败 " + ex.Message); }
                    f.Close();
                };
                t.Start();
            };
            Application.Run(f);
            return 0;
        }

        private static void DumpWindows()
        {
            uint pid = (uint)Process.GetCurrentProcess().Id;
            var sb = new System.Text.StringBuilder();
            EnumWindows((h, l) =>
            {
                uint p; GetWindowThreadProcessId(h, out p);
                if (p != pid || !IsWindowVisible(h)) return true;
                var t = new System.Text.StringBuilder(256);
                GetWindowText(h, t, 256);
                RECT r; GetWindowRect(h, out r);
                Say("   win " + t + " @ " + r.Left + "," + r.Top + " " + (r.Right - r.Left) + "x" + (r.Bottom - r.Top));
                return true;
            }, IntPtr.Zero);
        }

        private delegate bool EnumWindowsProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc cb, IntPtr l);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr h, System.Text.StringBuilder s, int n);

        private static void ShotWindow(dynamic app, string name)
        {
            try
            {
                IntPtr h = IntPtr.Zero;
                foreach (var p in Process.GetProcessesByName("POWERPNT"))
                {
                    if (p.MainWindowHandle != IntPtr.Zero) { h = p.MainWindowHandle; break; }
                }
                if (h == IntPtr.Zero) { Say("   找不到 PowerPoint 窗口"); return; }
                SetForegroundWindow(h);
                Thread.Sleep(1800);
                RECT r;
                GetWindowRect(h, out r);
                int w = r.Right - r.Left, ht = r.Bottom - r.Top;
                using (var bmp = new Bitmap(w, ht))
                using (var g = Graphics.FromImage(bmp))
                {
                    g.CopyFromScreen(r.Left, r.Top, 0, 0, new Size(w, ht));
                    bmp.Save(Path.Combine(_out, name + ".png"), ImageFormat.Png);
                }
                Say("   截图 " + name + ".png (" + w + "x" + ht + ")");
            }
            catch (Exception ex) { Say("   窗口截图失败 " + ex.Message); }
        }
    }
}
