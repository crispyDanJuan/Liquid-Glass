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
                if (Array.IndexOf(args, "copybug") >= 0) return CopyBugTest(app);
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
                if (Array.IndexOf(args, "trans") >= 0) return TransTest(app);
                if (Array.IndexOf(args, "anim") >= 0) return AnimTest(app);
                if (Array.IndexOf(args, "multianim") >= 0) return MultiAnimTest(app);
                if (Array.IndexOf(args, "clickloss") >= 0) return ClickLossTest(app);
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

        private static int MultiAnimTest(dynamic app)
        {
            var c = new LiquidGlassAddin.Connect();
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            int fails = 0;

            // ===== 场景 1：单块玻璃 3 次点击（Target 上挂：进入 -> 动作路径 -> 退出） =====
            Say("== 场景 1：单块玻璃 Target 上 3 次点击（进入 -> 移动 -> 退出） ==");
            dynamic s1 = pres.Slides.Add(1, 12);
            app.ActiveWindow.View.GotoSlide(1);
            s1.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG1";
            dynamic card1 = s1.Shapes.AddShape(5, 160, 160, 260, 160);
            card1.Name = "Card1";
            card1.Fill.ForeColor.RGB = 0x1B2B6B; card1.Line.Visible = 0;
            card1.TextFrame.TextRange.Text = "Glass 1";
            card1.TextFrame.TextRange.Font.Size = 24;
            card1.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            card1.Select();
            c.InsertWithApp(app);
            PumpIdle(1400);

            dynamic seq1 = s1.TimeLine.MainSequence;
            dynamic e1a = seq1.AddEffect(card1, 10, 0, 1); e1a.Timing.Duration = 0.5f; // Click 1: Fade In
            dynamic e1b = seq1.AddEffect(card1, 149, 0, 1); e1b.Timing.Duration = 0.8f; // Click 2: Path Right
            dynamic e1c = seq1.AddEffect(card1, 10, 0, 1); e1c.Exit = -1; e1c.Timing.Duration = 0.5f; // Click 3: Fade Out
            Say("   录制前: " + SeqDump(s1));

            card1.Select();
            string r1 = c.RecordPptAnimWithApp(app, 20, true, false);
            Say("   录制结果: " + r1);
            Say("   录制后: " + SeqDump(s1));

            // ===== 场景 2：单块玻璃 GlassShape 上 3 次点击（进入 -> 放大 -> 退出，keepOriginal=true） =====
            Say("== 场景 2：单块玻璃 GlassShape 上 3 次点击（进入 -> 强调 -> 退出） ==");
            dynamic s2 = pres.Slides.Add(2, 12);
            app.ActiveWindow.View.GotoSlide(2);
            s2.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG2";
            dynamic card2 = s2.Shapes.AddShape(5, 160, 160, 260, 160);
            card2.Name = "Card2";
            card2.Fill.ForeColor.RGB = 0x1B2B6B; card2.Line.Visible = 0;
            card2.Select();
            c.InsertWithApp(app);
            PumpIdle(1400);

            dynamic g2 = FindGlass(s2);
            dynamic seq2 = s2.TimeLine.MainSequence;
            dynamic e2a = seq2.AddEffect(g2, 10, 0, 1); e2a.Timing.Duration = 0.5f; // Click 1: Fade In on Glass
            dynamic e2b = seq2.AddEffect(g2, 75, 0, 1); e2b.Timing.Duration = 0.6f; // Click 2: Pulse on Glass
            dynamic e2c = seq2.AddEffect(g2, 10, 0, 1); e2c.Exit = -1; e2c.Timing.Duration = 0.5f; // Click 3: Fade Out on Glass
            Say("   录制前: " + SeqDump(s2));

            g2.Select();
            string r2 = c.RecordPptAnimWithApp(app, 20, true, false);
            Say("   录制结果: " + r2);
            Say("   录制后: " + SeqDump(s2));

            // 场景 2 再次更新视频（重录）：视频已被 ApplyPlan 自动选中，直接重录模拟「更新视频」
            Say("== 场景 2b：GlassShape 上重录一次（模拟点击「更新视频」） ==");
            app.ActiveWindow.View.GotoSlide(2);
            string r2b = c.RecordPptAnimWithApp(app, 20, true, false);
            Say("   重录结果: " + r2b);
            Say("   重录后: " + SeqDump(s2));

            // ===== 场景 3：两块玻璃（TargetShape）+ 普通文字交错 4 次点击（scopeAll=true） =====
            Say("== 场景 3：两块玻璃(Target) + 普通文字交错 4 次点击（scopeAll=true） ==");
            dynamic s3 = pres.Slides.Add(3, 12);
            app.ActiveWindow.View.GotoSlide(3);
            s3.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG3";

            dynamic cardA = s3.Shapes.AddShape(5, 80, 140, 220, 140);
            cardA.Name = "CardA"; cardA.Fill.ForeColor.RGB = 0x1B2B6B; cardA.Line.Visible = 0;
            cardA.TextFrame.TextRange.Text = "Glass A"; cardA.TextFrame.TextRange.Font.Size = 22; cardA.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            cardA.Select(); c.InsertWithApp(app); PumpIdle(1200);

            dynamic cardB = s3.Shapes.AddShape(5, 420, 140, 220, 140);
            cardB.Name = "CardB"; cardB.Fill.ForeColor.RGB = 0x6B2B1B; cardB.Line.Visible = 0;
            cardB.TextFrame.TextRange.Text = "Glass B"; cardB.TextFrame.TextRange.Font.Size = 22; cardB.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            cardB.Select(); c.InsertWithApp(app); PumpIdle(1200);

            dynamic note = s3.Shapes.AddTextbox(1, 80, 360, 300, 40);
            note.Name = "PlainNote"; note.TextFrame.TextRange.Text = "Plain Text";

            dynamic seq3 = s3.TimeLine.MainSequence;
            dynamic e3a = seq3.AddEffect(cardA, 10, 0, 1); e3a.Timing.Duration = 0.5f; // Click 1: Glass A In
            dynamic e3n = seq3.AddEffect(note, 10, 0, 1); e3n.Timing.Duration = 0.4f;  // Click 2: PlainNote In
            dynamic e3b = seq3.AddEffect(cardB, 10, 0, 1); e3b.Timing.Duration = 0.5f; // Click 3: Glass B In
            dynamic e3c = seq3.AddEffect(cardA, 10, 0, 1); e3c.Exit = -1; e3c.Timing.Duration = 0.5f; // Click 4: Glass A Out
            dynamic e3d = seq3.AddEffect(cardB, 149, 0, 2); e3d.Timing.Duration = 0.6f; // Click 4 (WithPrev): Glass B Right
            Say("   录制前: " + SeqDump(s3));

            cardA.Select();
            string r3 = c.RecordPptAnimWithApp(app, 20, true, true);
            Say("   录制结果: " + r3);
            Say("   录制后: " + SeqDump(s3));

            // ===== 场景 4：两块玻璃（GlassShape）+ 普通文字交错 4 次点击（scopeAll=true） =====
            Say("== 场景 4：两块玻璃(GlassShape) + 普通文字交错 4 次点击（scopeAll=true） ==");
            dynamic s4 = pres.Slides.Add(4, 12);
            app.ActiveWindow.View.GotoSlide(4);
            s4.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG4";

            dynamic card4A = s4.Shapes.AddShape(5, 80, 140, 220, 140);
            card4A.Name = "Card4A"; card4A.Fill.ForeColor.RGB = 0x1B2B6B; card4A.Line.Visible = 0;
            card4A.Select(); c.InsertWithApp(app); PumpIdle(1200);
            dynamic g4A = FindGlass(s4);

            dynamic card4B = s4.Shapes.AddShape(5, 420, 140, 220, 140);
            card4B.Name = "Card4B"; card4B.Fill.ForeColor.RGB = 0x6B2B1B; card4B.Line.Visible = 0;
            card4B.Select(); c.InsertWithApp(app); PumpIdle(1200);
            dynamic g4B = null;
            for (int i = 1; i <= (int)s4.Shapes.Count; i++)
            {
                dynamic sh = s4.Shapes[i];
                try { if ((string)sh.Tags["LG_Kind"] == "glass" && (int)sh.Id != (int)g4A.Id) { g4B = sh; break; } } catch { }
            }

            dynamic note4 = s4.Shapes.AddTextbox(1, 80, 360, 300, 40);
            note4.Name = "PlainNote4"; note4.TextFrame.TextRange.Text = "Plain Text 4";

            dynamic seq4 = s4.TimeLine.MainSequence;
            dynamic e4a = seq4.AddEffect(g4A, 10, 0, 1); e4a.Timing.Duration = 0.5f;   // Click 1: Glass A In
            dynamic e4n = seq4.AddEffect(note4, 10, 0, 1); e4n.Timing.Duration = 0.4f; // Click 2: PlainNote4 In
            dynamic e4b = seq4.AddEffect(g4B, 10, 0, 1); e4b.Timing.Duration = 0.5f;   // Click 3: Glass B In
            dynamic e4c = seq4.AddEffect(g4A, 10, 0, 1); e4c.Exit = -1; e4c.Timing.Duration = 0.5f; // Click 4: Glass A Out
            dynamic e4d = seq4.AddEffect(g4B, 149, 0, 2); e4d.Timing.Duration = 0.6f;  // Click 4 (WithPrev): Glass B Right
            Say("   录制前: " + SeqDump(s4));

            g4A.Select();
            string r4 = c.RecordPptAnimWithApp(app, 20, true, true);
            Say("   录制结果: " + r4);
            Say("   录制后: " + SeqDump(s4));

            // ===== 场景 5：GlassShape 自动开场(WithPrev) + 后续单击(OnClick) =====
            Say("== 场景 5：GlassShape 开场自动(WithPrev) + 第 1 次点击(OnClick) ==");
            dynamic s5 = pres.Slides.Add(5, 12);
            app.ActiveWindow.View.GotoSlide(5);
            s5.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG5";
            dynamic card5 = s5.Shapes.AddShape(5, 160, 160, 260, 160);
            card5.Name = "Card5"; card5.Fill.ForeColor.RGB = 0x1B2B6B; card5.Line.Visible = 0;
            card5.Select(); c.InsertWithApp(app); PumpIdle(1200);
            dynamic g5 = FindGlass(s5);

            dynamic seq5 = s5.TimeLine.MainSequence;
            dynamic e5a = seq5.AddEffect(g5, 10, 0, 2); e5a.Timing.Duration = 0.5f; // Click 0 (auto): Fade In
            dynamic e5b = seq5.AddEffect(g5, 10, 0, 1); e5b.Exit = -1; e5b.Timing.Duration = 0.5f; // Click 1: Fade Out
            Say("   录制前: " + SeqDump(s5));

            g5.Select();
            string r5 = c.RecordPptAnimWithApp(app, 20, true, false);
            Say("   录制结果: " + r5);
            Say("   录制后: " + SeqDump(s5));

            // 校验每一页 Z 序：所有接棒图 Hold 必须严格在视频 Anim 下方（防止半透明 PNG 叠在不透明视频上导致双层重影闪一下！）
            Say("== 接棒图 vs 视频 Z 序校验 ==");
            for (int si = 1; si <= 5; si++)
            {
                dynamic sl = pres.Slides[si];
                int maxHoldZ = 0, minVidZ = int.MaxValue;
                for (int k = 1; k <= (int)sl.Shapes.Count; k++)
                {
                    dynamic sh = sl.Shapes[k];
                    string kind = "";
                    try { kind = Convert.ToString(sh.Tags["LG_Kind"]); } catch { }
                    if (kind == "anim_hold" && k > maxHoldZ) maxHoldZ = k;
                    if (kind == "anim" && k < minVidZ) minVidZ = k;
                }
                bool zOk = (maxHoldZ == 0) || (maxHoldZ < minVidZ);
                Say("   Slide " + si + " maxHoldZ=" + maxHoldZ + " minVidZ=" + minVidZ + " (期望 hold < vid) " + (zOk ? "OK" : "FAIL"));
                if (!zOk) fails++;
            }

            // 真正进入放映视图检查每一页的真实 GetClickCount()！
            Say("== 放映视图真实点击数 GetClickCount() 校验 ==");
            int[] expectedClicks = new int[] { 3, 3, 4, 4, 1 };
            try
            {
                pres.SlideShowSettings.ShowType = 2; // ppShowTypeWindow
                dynamic ssw = pres.SlideShowSettings.Run();
                PumpIdle(800);
                for (int si = 1; si <= expectedClicks.Length; si++)
                {
                    ssw.View.GotoSlide(si);
                    PumpIdle(300);
                    int cc = (int)ssw.View.GetClickCount();
                    bool ok = cc == expectedClicks[si - 1];
                    Say("   Slide " + si + " GetClickCount=" + cc + " (期望 " + expectedClicks[si - 1] + ") " + (ok ? "OK" : "FAIL"));
                    if (!ok) fails++;
                }
                ssw.View.Exit();
                PumpIdle(400);
            }
            catch (Exception ex) { Say("   SlideShow EX: " + ex.Message); fails++; }

            // ===== 场景 6：直接在动画窗格调整顺序 -> 「更新视频」重渲染并清理旧视频 -> 「删除视频」恢复原玻璃 =====
            Say("== 场景 6：动画窗格调序后「更新视频」与「删除视频」 ==");
            app.ActiveWindow.View.GotoSlide(1);
            dynamic sq6 = s1.TimeLine.MainSequence;
            // 把第 3 个原动画（退出）挪到第 1 个原动画前，模拟用户在动画窗格拖动调序
            dynamic origExit = null;
            for (int k = 1; k <= (int)sq6.Count; k++)
            {
                dynamic ef = sq6.Item(k);
                string nm = ""; try { nm = Convert.ToString(ef.Shape.Name); } catch { }
                int exv = 0; try { exv = (int)ef.Exit; } catch { }
                if (nm == "Card1" && exv == -1) { origExit = ef; break; }
            }
            if (origExit != null) origExit.MoveTo(1);
            string u6 = c.UpdateSlideAnimWithApp(app);
            Say("   更新视频结果: " + u6);
            if (!u6.StartsWith("OK")) fails++;

            string d6 = c.DeleteSlideAnimWithApp(app);
            int leftArts = 0, visGlasses = 0;
            for (int k = 1; k <= (int)s1.Shapes.Count; k++)
            {
                dynamic sh = s1.Shapes[k];
                string kind = "";
                try { kind = Convert.ToString(sh.Tags["LG_Kind"]); } catch { }
                if (kind == "anim" || kind == "anim_hold") leftArts++;
                if (kind == "glass" && (int)sh.Visible != 0) visGlasses++;
            }
            Say("   删除视频结果: " + d6 + " 残留视频/接棒图=" + leftArts + " 恢复可见玻璃=" + visGlasses);
            if (!d6.StartsWith("OK") || leftArts != 0 || visGlasses < 1) fails++;

            Say(fails == 0 ? "MULTIANIM PASS" : ("MULTIANIM FAIL x" + fails));
            return fails == 0 ? 0 : 6;
        }

        private static string SelectionSummary(dynamic app)
        {
            try
            {
                dynamic sel = app.ActiveWindow.Selection;
                int t = (int)sel.Type;
                if (t != 2 && t != 3) return "type=" + t;
                dynamic rng = sel.ShapeRange;
                var parts = new System.Collections.Generic.List<string>();
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    parts.Add((int)s.Id + "(" + Convert.ToString(s.Name) + ")");
                }
                return "type=" + t + " [" + string.Join(",", parts.ToArray()) + "]";
            }
            catch (Exception ex) { return "EX:" + ex.Message; }
        }

        private static int ClickLossTest(dynamic app)
        {
            int fails = 0;
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;
            dynamic slide = pres.Slides.Add(1, 12);
            slide.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";

            try { app.ActiveWindow.ViewType = 1; } catch { }
            try { app.ActiveWindow.WindowState = 1; } catch { }
            try { app.ActiveWindow.Activate(); } catch { }
            IntPtr hPpt = IntPtr.Zero;
            foreach (var p in Process.GetProcessesByName("POWERPNT"))
                if (p.MainWindowHandle != IntPtr.Zero) { hPpt = p.MainWindowHandle; break; }
            if (hPpt != IntPtr.Zero) SetForegroundWindow(hPpt);
            PumpIdle(600);

            var c = new LiquidGlassAddin.Connect();

            dynamic a = slide.Shapes.AddShape(5, 160, 120, 300, 180);
            a.Name = "CardA"; a.Fill.ForeColor.RGB = 0x1B2B6B; a.Line.Visible = 0;
            a.TextFrame.TextRange.Text = "CARD A";
            a.Select();
            c.InsertWithApp(app);
            PumpIdle(1500);

            int ga0 = GlassIdAt(slide, 1);
            // 1) 单玻璃点选 CardA（用 StartFast/StopFast 零位移精准模拟"点击已选中玻璃触发鼠标按放预览"）
            a.Select();
            PumpIdle(100);
            Say("1) 单玻璃零位移点击 CardA: glassA=" + ga0 + " cardA=" + (int)a.Id + " sel=" + SelectionSummary(app));
            c.StartFastWithApp(app);
            Thread.Sleep(90);
            c.StopFastWithApp(app);
            PumpIdle(2200);
            int ga1 = GlassIdAt(slide, 1);
            string sel1After = SelectionSummary(app);
            Say("   等 2.2 秒后: glassA=" + ga1 + " (是否误触发重渲染=" + (ga1 != ga0) + ") sel=" + sel1After);
            if (ga1 != ga0 || !sel1After.Contains(Convert.ToString((int)a.Id) + "(")) fails++;

            // 1b) 单玻璃真拖动 (+40pt) 触发 ApplyAuto，CardA 仍需保持选中
            a.Select();
            PumpIdle(100);
            Say("1b) 单玻璃真拖动 CardA (+40pt) 等待 ApplyAuto:");
            c.StartFastWithApp(app);
            a.Left = (float)((double)a.Left + 40);
            Thread.Sleep(60);
            c.StopFastWithApp(app);
            PumpIdle(2200);
            int ga1b = GlassIdAt(slide, 1);
            string sel1bAfter = SelectionSummary(app);
            Say("   ApplyAuto 后: glassA " + ga1 + "->" + ga1b + " sel=" + sel1bAfter);
            if (ga1b == ga1 || !sel1bAfter.Contains(Convert.ToString((int)a.Id) + "(")) fails++;

            // 2) 加入第二块重叠玻璃 CardB 后，再零位移点击 CardA（不拖动）
            dynamic b = slide.Shapes.AddShape(5, 360, 180, 300, 180);
            b.Name = "CardB"; b.Fill.ForeColor.RGB = 0x6B1B2B; b.Line.Visible = 0;
            b.TextFrame.TextRange.Text = "CARD B";
            b.Select();
            c.InsertWithApp(app);
            PumpIdle(1500);

            int gaBefore2 = GlassIdAt(slide, 1);
            int gbBefore2 = GlassIdAt(slide, 2);
            a.Select();
            PumpIdle(100);
            Say("2) 双玻璃零位移点击 CardA: glassA=" + gaBefore2 + " glassB=" + gbBefore2 + " sel=" + SelectionSummary(app));
            c.StartFastWithApp(app);
            Thread.Sleep(90);
            c.StopFastWithApp(app);
            PumpIdle(2500);
            int gaAfter2 = GlassIdAt(slide, 1);
            int gbAfter2 = GlassIdAt(slide, 2);
            string sel2After = SelectionSummary(app);
            Say("   等 2.5 秒后: glassA=" + gaAfter2 + " glassB=" + gbAfter2 + " (是否误触发重渲染=" + (gaAfter2 != gaBefore2 || gbAfter2 != gbBefore2) + ") sel=" + sel2After);
            if (gaAfter2 != gaBefore2 || gbAfter2 != gbBefore2 || !sel2After.Contains(Convert.ToString((int)a.Id) + "(")) fails++;

            // 3) 真拖动 CardA (+60pt) 并松手等待重叠 Rebuild，CardA 必须保持选中（绝不能丢选区）
            a.Select();
            PumpIdle(150);
            Say("3) 双玻璃真拖动 CardA (+60pt) 并松手等待重建:");
            c.StartFastWithApp(app);
            a.Left = (float)((double)a.Left + 60);
            Thread.Sleep(60);
            c.StopFastWithApp(app);
            PumpIdle(2500);
            string sel3After = SelectionSummary(app);
            Say("   真拖动+重渲染后: sel=" + sel3After);
            if (!sel3After.Contains(Convert.ToString((int)a.Id) + "(")) fails++;

            // 4) 如果用户选中上层玻璃本身，下层变化触发上层 Rebuild 后，新上层玻璃也必须保持选中！
            int gbNow = GlassIdAt(slide, 2);
            SelectById(slide, gbNow);
            PumpIdle(200);
            Say("4) 选中上层玻璃本体后触发重建:");
            a.Left = (float)((double)a.Left - 20);
            PumpIdle(2500);
            int gbNew = GlassIdAt(slide, 2);
            string sel4After = SelectionSummary(app);
            Say("   上层玻璃重建 " + gbNow + "->" + gbNew + " 后: sel=" + sel4After);
            if (!sel4After.Contains(gbNew.ToString() + "(")) fails++;

            // 5) 多选 [CardA, CardB] 后下层触发重建，两个目标都必须保持选中！
            slide.Shapes.Range(new object[] { IndexOf(slide, (int)a.Id), IndexOf(slide, (int)b.Id) }).Select();
            PumpIdle(200);
            Say("5) 多选 [CardA, CardB] 后触发重建:");
            a.Left = (float)((double)a.Left - 20);
            PumpIdle(2500);
            string sel5After = SelectionSummary(app);
            Say("   多选重建后: sel=" + sel5After);
            if (!sel5After.Contains(Convert.ToString((int)a.Id) + "(") || !sel5After.Contains(Convert.ToString((int)b.Id) + "(")) fails++;

            Say(fails == 0 ? "CLICKLOSS PASS" : ("CLICKLOSS FAIL x" + fails));
            return fails == 0 ? 0 : 7;
        }

        /* ---------------- 跨页切换端到端 ---------------- */

        private static dynamic MakeGlassSlide(dynamic app, dynamic pres, LiquidGlassAddin.Connect c, int idx,
            float x, float y, float w, float h, bool photoBg, int bgColor)
        {
            dynamic s = pres.Slides.Add(idx, 12);
            app.ActiveWindow.View.GotoSlide(idx);
            if (photoBg)
                s.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG";
            else
            {
                dynamic r = s.Shapes.AddShape(1, 0, 0, 960, 540);
                r.Name = "BG"; r.Fill.ForeColor.RGB = bgColor; r.Line.Visible = 0;
                dynamic stripe = s.Shapes.AddShape(1, 0, 230, 960, 80);
                stripe.Name = "Stripe"; stripe.Fill.ForeColor.RGB = 0xFFFFFF; stripe.Line.Visible = 0;
            }
            dynamic card = s.Shapes.AddShape(5, x, y, w, h);
            card.Name = "!!hero";
            card.Fill.ForeColor.RGB = 0x1B2B6B; card.Line.Visible = 0;
            card.TextFrame.TextRange.Text = "Liquid Glass";
            card.TextFrame.TextRange.Font.Size = 26;
            card.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            card.Select();
            c.InsertWithApp(app);
            PumpIdle(1500);
            return s;
        }

        private static double ImgDiff(string a, string b)
        {
            using (var ba = new Bitmap(a)) using (var bb0 = new Bitmap(b))
            using (var bb = new Bitmap(bb0, ba.Width, ba.Height))
            {
                long sum = 0; int n = 0;
                for (int y = 0; y < ba.Height; y += 4)
                    for (int x = 0; x < ba.Width; x += 4)
                    {
                        Color p = ba.GetPixel(x, y), q = bb.GetPixel(x, y);
                        sum += Math.Abs(p.R - q.R) + Math.Abs(p.G - q.G) + Math.Abs(p.B - q.B); n++;
                    }
                return (double)sum / (n * 3);
            }
        }

        private static dynamic FindTrans(dynamic slide)
        {
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
            {
                dynamic s = slide.Shapes[i];
                try { if ((string)s.Tags["LG_Kind"] == "trans") return s; } catch { }
            }
            return null;
        }

        private static string SeqDump(dynamic slide)
        {
            var sb = new System.Text.StringBuilder();
            dynamic seq = slide.TimeLine.MainSequence;
            for (int i = 1; i <= (int)seq.Count; i++)
            {
                dynamic ef = seq[i];
                sb.Append("[" + i + " " + ef.Shape.Name + " type=" + ef.EffectType + " exit=" + ef.Exit
                    + " trig=" + ef.Timing.TriggerType + " delay=" + ((float)ef.Timing.TriggerDelayTime).ToString("0.00") + "] ");
            }
            return sb.ToString();
        }

        private static int TransTest(dynamic app)
        {
            string outDir = Path.Combine(_out, "trans");
            try { if (Directory.Exists(outDir)) Directory.Delete(outDir, true); } catch { }
            Directory.CreateDirectory(outDir);
            int fails = 0;
            var c = new LiquidGlassAddin.Connect();
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;

            // 两页同一张底图，玻璃从左上小卡片变到右下大卡片
            dynamic s1 = MakeGlassSlide(app, pres, c, 1, 80, 80, 300, 160, true, 0);
            dynamic s2 = MakeGlassSlide(app, pres, c, 2, 480, 250, 420, 230, true, 0);
            s2.SlideShowTransition.EntryEffect = 3954;
            s2.SlideShowTransition.Duration = 1.2f;

            // B 页加一个「与上一动画同时」的普通文字进入 + 一个「上一动画之后」，用来验证顺延与还原
            dynamic note = s2.Shapes.AddTextbox(1, 40, 470, 300, 40);
            note.Name = "Note"; note.TextFrame.TextRange.Text = "note";
            dynamic note2 = s2.Shapes.AddTextbox(1, 40, 20, 300, 40);
            note2.Name = "Note2"; note2.TextFrame.TextRange.Text = "note2";
            dynamic e1 = s2.TimeLine.MainSequence.AddEffect(note, 10, 0, 2);   // 淡入，同时
            e1.Timing.TriggerDelayTime = 0.3f;
            dynamic e2 = s2.TimeLine.MainSequence.AddEffect(note2, 10, 0, 3);  // 淡入，之后
            Say("B 页原始动画: " + SeqDump(s2));

            // 先导出两页的静态参考图（生成前）
            string refA = Path.Combine(outDir, "refA.png"), refB = Path.Combine(outDir, "refB.png");
            s1.Export(refA, "PNG", 1280, 720);
            note.Visible = 0; note2.Visible = 0;
            s2.Export(refB, "PNG", 1280, 720);
            note.Visible = -1; note2.Visible = -1;

            // ===== 测试 1：底图相同 + 平滑 + 开场临时视频 =====
            Say("== 测试 1：同底图平滑 / 开场视频 ==");
            app.ActiveWindow.View.GotoSlide(2);
            var sw = Stopwatch.StartNew();
            string r1 = c.RecordTransitionWithApp(app, "inplace", 1.2, 30, 720, false);
            Say("   " + sw.ElapsedMilliseconds + "ms " + r1);
            dynamic v1 = FindTrans(s2);
            int eff1 = (int)s2.SlideShowTransition.EntryEffect;
            Say("   视频=" + (v1 != null) + " B页切换=" + eff1 + "(期望0) 备份=" + s2.Tags["LG_TransOrigEffect"]);
            Say("   时间轴: " + SeqDump(s2));
            if (v1 == null || eff1 != 0) fails++;
            // 视频文件在 %APPDATA%/LiquidGlass/trans 里，取最新一个
            string transDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "LiquidGlass", "trans");
            string latest = LatestMp4(transDir);
            string d1 = c.DumpVideoFrames(latest, Path.Combine(outDir, "t1"), new[] { 0, 9, 18, 27, -1 });
            Say("   抽帧: " + d1 + "  " + latest);
            string t1dir = Path.Combine(outDir, "t1");
            string[] fr1 = Directory.GetFiles(t1dir, "f*.png"); Array.Sort(fr1);
            if (fr1.Length >= 2)
            {
                double dA = ImgDiff(fr1[0], refA), dB = ImgDiff(fr1[fr1.Length - 1], refB);
                Say("   首帧 vs A页差异=" + dA.ToString("0.00") + "  尾帧 vs B页差异=" + dB.ToString("0.00") + "（期望 < 7.5）");
                if (dA > 7.5 || dB > 7.5) fails++;
            }
            else fails++;

            // 删掉视频 → 自动还原
            Say("== 删视频 → 等自动还原 ==");
            if (v1 != null) v1.Delete();
            PumpIdle(3000);
            int effR = (int)s2.SlideShowTransition.EntryEffect;
            Say("   B页切换=" + effR + "(期望3954) 时长=" + s2.SlideShowTransition.Duration + "  时间轴: " + SeqDump(s2));
            if (effR != 3954) fails++;

            // ===== 测试 2：B 页换底图（走 PPT 原生底图）+ 过渡页 =====
            Say("== 测试 2：不同底图平滑 / 过渡页 ==");
            dynamic s3 = MakeGlassSlide(app, pres, c, 3, 500, 120, 360, 200, false, 0x7A3B12);
            s3.SlideShowTransition.EntryEffect = 3954;
            s3.SlideShowTransition.Duration = 1.0f;
            string refC = Path.Combine(outDir, "refC.png");
            s3.Export(refC, "PNG", 1280, 720);
            // 这里 A 页是第 2 页：导出它不带注释的终态
            string refB2 = Path.Combine(outDir, "refB2.png");
            s2.Export(refB2, "PNG", 1280, 720);
            app.ActiveWindow.View.GotoSlide(3);
            int before = (int)pres.Slides.Count;
            sw.Restart();
            string r2 = c.RecordTransitionWithApp(app, "bridge", 1.0, 30, 720, false);
            Say("   " + sw.ElapsedMilliseconds + "ms " + r2);
            int after = (int)pres.Slides.Count;
            dynamic bridge = pres.Slides[3];
            string isBridge = ""; try { isBridge = (string)bridge.Tags["LG_TransBridge"]; } catch { }
            Say("   页数 " + before + "→" + after + "(期望+1) 第3页是过渡页=" + isBridge + " 自动换片=" + bridge.SlideShowTransition.AdvanceOnTime + "/" + bridge.SlideShowTransition.AdvanceTime
                + "  目标页切换=" + pres.Slides[4].SlideShowTransition.EntryEffect);
            if (after != before + 1 || isBridge != "1") fails++;
            string latest2 = LatestMp4(transDir);
            string d2 = c.DumpVideoFrames(latest2, Path.Combine(outDir, "t2"), new[] { 0, 8, 15, 22, -1 });
            Say("   抽帧: " + d2);
            string[] fr2 = Directory.GetFiles(Path.Combine(outDir, "t2"), "f*.png"); Array.Sort(fr2);
            if (fr2.Length >= 2)
            {
                double dA = ImgDiff(fr2[0], refB2), dB = ImgDiff(fr2[fr2.Length - 1], refC);
                Say("   首帧 vs 上一页=" + dA.ToString("0.00") + "  尾帧 vs 目标页=" + dB.ToString("0.00") + "（期望 < 7.5）");
                if (dA > 7.5 || dB > 7.5) fails++;
            }
            else fails++;

            // 重录：过渡页应复用，不应越来越多
            app.ActiveWindow.View.GotoSlide(4);
            string r3 = c.RecordTransitionWithApp(app, "bridge", 1.0, 30, 720, false);
            Say("   重录: " + r3 + " 页数=" + pres.Slides.Count + "(期望" + after + ")");
            if ((int)pres.Slides.Count != after) fails++;

            // 切回开场模式：过渡页应被删掉
            string r4 = c.RecordTransitionWithApp(app, "inplace", 1.0, 30, 720, false);
            Say("   改成开场模式: " + r4 + " 页数=" + pres.Slides.Count + "(期望" + before + ")");
            if ((int)pres.Slides.Count != before) fails++;

            // ===== 测试 3：推进切换（Push 3853）+ 跨页固定悬浮玻璃 =====
            Say("== 测试 3：推进切换（Push 3853）/ 原地悬浮玻璃 ==");
            dynamic s4 = pres.Slides.Add(4, 12);
            app.ActiveWindow.View.GotoSlide(4);
            dynamic bg4 = s4.Shapes.AddShape(1, 0, 0, 960, 540); bg4.Name = "BG4"; bg4.Fill.ForeColor.RGB = 0x2233AA; bg4.Line.Visible = 0;
            dynamic bar4 = s4.Shapes.AddShape(1, 0, 200, 960, 140); bar4.Name = "Bar4"; bar4.Fill.ForeColor.RGB = 0xFFFFFF; bar4.Line.Visible = 0;
            dynamic fix4 = s4.Shapes.AddShape(5, 280, 150, 400, 240);
            fix4.Name = "!!fixed"; fix4.Fill.ForeColor.RGB = 0x1B2B6B; fix4.Line.Visible = 0;
            fix4.TextFrame.TextRange.Text = "Fixed HUD"; fix4.TextFrame.TextRange.Font.Size = 26; fix4.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            fix4.Select(); c.InsertWithApp(app); PumpIdle(1500);

            dynamic s5 = pres.Slides.Add(5, 12);
            app.ActiveWindow.View.GotoSlide(5);
            dynamic bg5 = s5.Shapes.AddShape(1, 0, 0, 960, 540); bg5.Name = "BG5"; bg5.Fill.ForeColor.RGB = 0xAA4411; bg5.Line.Visible = 0;
            dynamic bar5 = s5.Shapes.AddShape(1, 410, 0, 140, 540); bar5.Name = "Bar5"; bar5.Fill.ForeColor.RGB = 0x44EEFF; bar5.Line.Visible = 0;
            dynamic fix5 = s5.Shapes.AddShape(5, 280, 150, 400, 240);
            fix5.Name = "!!fixed"; fix5.Fill.ForeColor.RGB = 0x1B2B6B; fix5.Line.Visible = 0;
            fix5.TextFrame.TextRange.Text = "Fixed HUD"; fix5.TextFrame.TextRange.Font.Size = 26; fix5.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            fix5.Select(); c.InsertWithApp(app); PumpIdle(1500);
            s5.SlideShowTransition.EntryEffect = 3853; // ppEffectPushLeft
            s5.SlideShowTransition.Duration = 1.0f;

            string refS4 = Path.Combine(outDir, "refS4.png"), refS5 = Path.Combine(outDir, "refS5.png");
            s4.Export(refS4, "PNG", 1280, 720);
            s5.Export(refS5, "PNG", 1280, 720);

            app.ActiveWindow.View.GotoSlide(5);
            string r5 = c.RecordTransitionWithApp(app, "inplace", 1.0, 30, 720, false);
            Say("   " + r5);
            string latest3 = LatestMp4(transDir);
            string d3 = c.DumpVideoFrames(latest3, Path.Combine(outDir, "t3"), new[] { 0, 8, 15, 22, -1 });
            Say("   抽帧: " + d3);
            string[] fr3 = Directory.GetFiles(Path.Combine(outDir, "t3"), "f*.png"); Array.Sort(fr3);
            if (fr3.Length >= 2)
            {
                double dA = ImgDiff(fr3[0], refS4), dB = ImgDiff(fr3[fr3.Length - 1], refS5);
                Say("   首帧 vs S4差异=" + dA.ToString("0.00") + "  尾帧 vs S5差异=" + dB.ToString("0.00") + "（期望 < 3.5）");
                if (dA > 3.5 || dB > 3.5) fails++;
            }
            else fails++;

            // ===== 测试 4：正圆 ↔ 圆角矩形 !! 跨页连续变形 =====
            Say("== 测试 4：正圆 ↔ 圆角矩形连续变形 ==");
            dynamic s6 = pres.Slides.Add(6, 12);
            app.ActiveWindow.View.GotoSlide(6);
            s6.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG6";
            dynamic oval6 = s6.Shapes.AddShape(9, 120, 150, 220, 220); // msoShapeOval = 9
            oval6.Name = "!!morphshape"; oval6.Fill.ForeColor.RGB = 0x1B2B6B; oval6.Line.Visible = 0;
            oval6.TextFrame.TextRange.Text = "Morph"; oval6.TextFrame.TextRange.Font.Size = 24; oval6.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            oval6.Select(); c.InsertWithApp(app); PumpIdle(1500);

            dynamic s7 = pres.Slides.Add(7, 12);
            app.ActiveWindow.View.GotoSlide(7);
            s7.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG7";
            dynamic rrect7 = s7.Shapes.AddShape(5, 480, 130, 380, 260); // msoShapeRoundedRectangle = 5
            rrect7.Name = "!!morphshape"; rrect7.Fill.ForeColor.RGB = 0x1B2B6B; rrect7.Line.Visible = 0;
            rrect7.TextFrame.TextRange.Text = "Morph"; rrect7.TextFrame.TextRange.Font.Size = 24; rrect7.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;
            rrect7.Select(); c.InsertWithApp(app); PumpIdle(1500);
            s7.SlideShowTransition.EntryEffect = 3954;
            s7.SlideShowTransition.Duration = 1.0f;

            string refS6 = Path.Combine(outDir, "refS6.png"), refS7 = Path.Combine(outDir, "refS7.png");
            s6.Export(refS6, "PNG", 1280, 720);
            s7.Export(refS7, "PNG", 1280, 720);

            app.ActiveWindow.View.GotoSlide(7);
            string r6 = c.RecordTransitionWithApp(app, "inplace", 1.0, 30, 720, false);
            Say("   " + r6);
            string latest4 = LatestMp4(transDir);
            string d4 = c.DumpVideoFrames(latest4, Path.Combine(outDir, "t4"), new[] { 0, 8, 15, 22, -1 });
            Say("   抽帧: " + d4);
            string[] fr4 = Directory.GetFiles(Path.Combine(outDir, "t4"), "f*.png"); Array.Sort(fr4);
            if (fr4.Length >= 2)
            {
                double dA = ImgDiff(fr4[0], refS6), dB = ImgDiff(fr4[fr4.Length - 1], refS7);
                Say("   首帧 vs S6差异=" + dA.ToString("0.00") + "  尾帧 vs S7差异=" + dB.ToString("0.00") + "（期望 < 7.5）");
                if (dA > 7.5 || dB > 7.5) fails++;
            }
            else fails++;

            // ===== 测试 5：1080p 默认高清 + 不同底图平滑（验证 1920x1080 H.264 1088 宏块对齐不闪退） =====
            Say("== 测试 5：1080p 默认高清 + 不同底图平滑 ==");
            dynamic s8 = MakeGlassSlide(app, pres, c, 8, 120, 140, 320, 180, false, 0x226622);
            s8.SlideShowTransition.EntryEffect = 3954;
            s8.SlideShowTransition.Duration = 1.0f;
            string refS8 = Path.Combine(outDir, "refS8.png");
            s8.Export(refS8, "PNG", 1920, 1080);

            app.ActiveWindow.View.GotoSlide(8);
            string r7 = c.RecordTransitionWithApp(app, "inplace", 1.0, 30, 1080, false);
            Say("   " + r7);
            if (!r7.StartsWith("OK")) fails++;
            string latest5 = LatestMp4(transDir);
            string d5 = c.DumpVideoFrames(latest5, Path.Combine(outDir, "t5"), new[] { 0, -1 });
            Say("   抽帧: " + d5);
            if (!d5.Contains("1920x1080")) fails++;
            string[] fr5 = Directory.GetFiles(Path.Combine(outDir, "t5"), "f*.png"); Array.Sort(fr5);
            if (fr5.Length >= 2)
            {
                double dA = ImgDiff(fr5[0], refS7), dB = ImgDiff(fr5[fr5.Length - 1], refS8);
                Say("   首帧 vs S7差异=" + dA.ToString("0.00") + "  尾帧 vs S8差异=" + dB.ToString("0.00") + "（期望 < 7.5）");
                if (dA > 7.5 || dB > 7.5) fails++;
            }
            else fails++;

            Say(fails == 0 ? "TRANS PASS" : ("TRANS FAIL x" + fails));
            return fails == 0 ? 0 : 5;
        }

        private static string LatestMp4(string dir)
        {
            string best = null; DateTime bt = DateTime.MinValue;
            foreach (var f in Directory.GetFiles(dir, "lg_trans_*.mp4"))
            {
                var t = File.GetLastWriteTimeUtc(f);
                if (t > bt) { bt = t; best = f; }
            }
            return best;
        }

        /* ---------------- 复制防放大 + 圆角防丢失专项测试 ---------------- */

        private static System.Collections.Generic.Dictionary<string, object> ReadGlassTag(dynamic sh)
        {
            try
            {
                if ((string)sh.Tags["LG_Kind"] != "glass") return null;
                string raw = (string)sh.Tags["LG_Data"];
                if (string.IsNullOrEmpty(raw)) return null;
                return new System.Web.Script.Serialization.JavaScriptSerializer()
                    .Deserialize<System.Collections.Generic.Dictionary<string, object>>(raw);
            }
            catch { return null; }
        }

        private static int TagInt(System.Collections.Generic.Dictionary<string, object> d, string k, int def = 0)
        {
            object v;
            if (d == null || !d.TryGetValue(k, out v) || v == null) return def;
            return Convert.ToInt32(v, System.Globalization.CultureInfo.InvariantCulture);
        }

        private static double TagDbl(System.Collections.Generic.Dictionary<string, object> d, string k, double def = 0)
        {
            object v;
            if (d == null || !d.TryGetValue(k, out v) || v == null) return def;
            return Convert.ToDouble(v, System.Globalization.CultureInfo.InvariantCulture);
        }

        private static double[] TagArr(System.Collections.Generic.Dictionary<string, object> d, string k)
        {
            object v;
            if (d == null || !d.TryGetValue(k, out v) || v == null) return null;
            var list = v as System.Collections.ArrayList;
            if (list == null) return null;
            var res = new double[list.Count];
            for (int i = 0; i < list.Count; i++)
                res[i] = Convert.ToDouble(list[i], System.Globalization.CultureInfo.InvariantCulture);
            return res;
        }

        private static int CopyBugTest(dynamic app)
        {
            string logPath = Path.Combine(Path.GetTempPath(), "lg_addin.log");
            long logLenBefore = File.Exists(logPath) ? new FileInfo(logPath).Length : 0;
            int fails = 0;
            var c = new LiquidGlassAddin.Connect();
            dynamic pres = NewPres(app);
            pres.PageSetup.SlideWidth = 960; pres.PageSetup.SlideHeight = 540;

            // ===== 场景 A：不等比拉伸圆角矩形防放大与保圆角 =====
            Say("== 场景 A：不等比拉伸圆角矩形防放大 + 保圆角 ==");
            dynamic s1 = pres.Slides.Add(1, 12);
            app.ActiveWindow.View.GotoSlide(1);
            s1.Shapes.AddPicture(Path.Combine(_root, @"studio\assets\bg-photo.jpg"), 0, -1, 0, 0, 960, 540).Name = "BG1";
            dynamic r1 = s1.Shapes.AddShape(5, 160, 140, 220, 140);
            r1.Name = "RR1"; r1.Adjustments[1] = 0.25f;
            r1.Fill.ForeColor.RGB = 0x1B2B6B; r1.Line.Visible = 0;
            r1.Select(); c.InsertWithApp(app); PumpIdle(1200);

            dynamic g1 = FindGlass(s1);
            var inf1 = ReadGlassTag(g1);
            int lock1 = (int)g1.LockAspectRatio;
            Say("   初始: LockAspectRatio=" + lock1 + "(期望0) sh=" + TagInt(inf1, "sh") + "(期望4) rr=" + TagDbl(inf1, "rr").ToString("0.0"));
            if (lock1 != 0 || TagInt(inf1, "sh") != 4) fails++;

            // 宽拉大 1.8x (396)，高缩小 0.7x (98)
            r1.Width = 396f; r1.Height = 98f;
            PumpIdle(2500);

            g1 = FindGlass(s1);
            inf1 = ReadGlassTag(g1);
            double[] pad1 = TagArr(inf1, "pad");
            double tw1 = (double)r1.Width, th1 = (double)r1.Height;
            double gw1 = (double)g1.Width, gh1 = (double)g1.Height;
            Say("   拉伸后: target=" + tw1.ToString("0.0") + "x" + th1.ToString("0.0")
                + " glass=" + gw1.ToString("0.0") + "x" + gh1.ToString("0.0")
                + " sh=" + TagInt(inf1, "sh"));
            if (Math.Abs(tw1 - 396.0) > 2.0 || Math.Abs(th1 - 98.0) > 2.0) fails++;
            if (pad1 == null || Math.Abs(gw1 - (tw1 + pad1[0] + pad1[2])) > 2.5 || Math.Abs(gh1 - (th1 + pad1[1] + pad1[3])) > 2.5) fails++;
            if (TagInt(inf1, "sh") != 4) fails++;

            // ===== 场景 B：跨页粘贴 + tid 撞号自绑防无限放大 =====
            Say("== 场景 B：跨页粘贴 + tid 自绑防放大 ==");
            dynamic s2 = pres.Slides.Add(2, 12);
            app.ActiveWindow.View.GotoSlide(2);
            dynamic bg2 = s2.Shapes.AddShape(1, 0, 0, 960, 540);
            bg2.Name = "BG2"; bg2.Fill.ForeColor.RGB = 0x334455; bg2.Line.Visible = 0;

            // 把 s1 的圆角矩形与玻璃一起复制到 s2（Range 需要 ZOrderPosition 索引）
            s1.Shapes.Range(new int[] { (int)r1.ZOrderPosition, (int)g1.ZOrderPosition }).Copy();
            s2.Shapes.Paste();
            PumpIdle(2500);

            // 再额外插入一张故意把 tid 指向自己 ID 的异常玻璃图，验证 WatchTick 安全降级不放大
            string pngPath = Path.Combine(_root, @"studio\assets\bg-photo.jpg");
            dynamic rogue = s2.Shapes.AddPicture(pngPath, 0, -1, 100f, 320f, 180f, 110f);
            rogue.Name = "LiquidGlass";
            string rawR = (string)g1.Tags["LG_Data"];
            var js = new System.Web.Script.Serialization.JavaScriptSerializer();
            var dR = js.Deserialize<System.Collections.Generic.Dictionary<string, object>>(rawR);
            dR["tid"] = (int)rogue.Id;
            dR["sid"] = (int)s2.SlideID;
            dR["rect"] = new double[] { 100.0 + pad1[0], 320.0 + pad1[1], 180.0 - pad1[0] - pad1[2], 110.0 - pad1[1] - pad1[3] };
            rogue.Tags.Add("LG_Kind", "glass");
            rogue.Tags.Add("LG_Data", js.Serialize(dR));
            PumpIdle(2500);

            double rw = (double)rogue.Width, rh = (double)rogue.Height;
            var infRogue = ReadGlassTag(rogue);
            Say("   自绑异常玻璃: 尺寸=" + rw.ToString("0.0") + "x" + rh.ToString("0.0") + "(期望180x110) tid=" + TagInt(infRogue, "tid", -1) + "(期望0)");
            if (Math.Abs(rw - 180.0) > 1.0 || Math.Abs(rh - 110.0) > 1.0 || TagInt(infRogue, "tid", -1) != 0) fails++;

            // 校验 s2 上正常复制的圆角矩形玻璃没变直角且没放大
            int s2ValidGlass = 0;
            for (int i = 1; i <= (int)s2.Shapes.Count; i++)
            {
                dynamic sh = s2.Shapes[i];
                if ((int)sh.Id == (int)rogue.Id) continue;
                var inf2 = ReadGlassTag(sh);
                if (inf2 == null) continue;
                Say("   s2 复制玻璃: size=" + ((double)sh.Width).ToString("0.0") + "x" + ((double)sh.Height).ToString("0.0") + " sh=" + TagInt(inf2, "sh"));
                if (TagInt(inf2, "sh") != 4 || Math.Abs((double)sh.Width - gw1) > 4.0) fails++;
                s2ValidGlass++;
            }
            if (s2ValidGlass != 1) fails++;

            // ===== 场景 C：同页只复制透明圆角矩形目标形状 =====
            Say("== 场景 C：同页只复制透明圆角矩形目标 ==");
            app.ActiveWindow.View.GotoSlide(1);
            r1.Copy();
            dynamic pasted = s1.Shapes.Paste()[1];
            pasted.Left = 500f; pasted.Top = 340f;
            PumpIdle(2500);

            int s1Glasses = 0;
            for (int i = 1; i <= (int)s1.Shapes.Count; i++)
            {
                dynamic sh = s1.Shapes[i];
                var infC = ReadGlassTag(sh);
                if (infC == null) continue;
                double[] rc = TagArr(infC, "rect");
                Say("   s1 玻璃#" + (++s1Glasses) + ": sh=" + TagInt(infC, "sh") + " card=" + rc[2].ToString("0.0") + "x" + rc[3].ToString("0.0"));
                if (TagInt(infC, "sh") != 4 || Math.Abs(rc[2] - 396.0) > 2.0 || Math.Abs(rc[3] - 98.0) > 2.0) fails++;
            }
            if (s1Glasses != 2) fails++;

            // ===== 场景 D：跨页只复制玻璃图片 + 移动后底图随新位置更新 =====
            Say("== 场景 D：跨页只复制玻璃图片 + 移动更新底图 ==");
            dynamic pres2 = NewPres(app);
            pres2.PageSetup.SlideWidth = 960; pres2.PageSetup.SlideHeight = 540;
            dynamic sd1 = pres2.Slides.Add(1, 12);
            app.ActiveWindow.View.GotoSlide(1);
            dynamic bgRed = sd1.Shapes.AddShape(1, 0, 0, 960, 540);
            bgRed.Name = "BG_RED"; bgRed.Fill.ForeColor.RGB = 0x1414DC; bgRed.Line.Visible = 0; // BGR -> RGB(220,20,20)
            dynamic cardD = sd1.Shapes.AddShape(5, 100, 120, 220, 140);
            cardD.Name = "CardD"; cardD.Adjustments[1] = 0.22f;
            cardD.Fill.ForeColor.RGB = 0x222222; cardD.Line.Visible = 0;
            cardD.Select(); c.InsertWithApp(app); PumpIdle(1500);
            dynamic gd1 = FindGlass(sd1);

            dynamic sd2 = pres2.Slides.Add(2, 12);
            app.ActiveWindow.View.GotoSlide(2);
            dynamic bgBlue = sd2.Shapes.AddShape(1, 0, 0, 960, 540);
            bgBlue.Name = "BG_BLUE"; bgBlue.Fill.ForeColor.RGB = 0xDC2814; bgBlue.Line.Visible = 0; // BGR -> RGB(20,40,220)

            gd1.Copy();
            sd2.Shapes.Paste();
            PumpIdle(3500);

            dynamic gd2 = FindGlass(sd2);
            var infD2 = gd2 != null ? ReadGlassTag(gd2) : null;
            int tidD2 = infD2 != null ? TagInt(infD2, "tid", 0) : 0;
            int shD2 = infD2 != null ? TagInt(infD2, "sh", 0) : 0;
            int sidD2 = infD2 != null ? TagInt(infD2, "sid", 0) : 0;
            double[] rcD2 = infD2 != null ? TagArr(infD2, "rect") : null;
            int[] rgbD2 = rcD2 != null ? SampleSlideCardRgb(sd2, rcD2[0], rcD2[1], rcD2[2], rcD2[3], "d_paste_blue") : new int[] { 0, 0, 0 };
            Say("   跨页单粘玻璃: tid=" + tidD2 + " sh=" + shD2 + " sid=" + sidD2 + "/" + (int)sd2.SlideID
                + " RGB=(" + rgbD2[0] + "," + rgbD2[1] + "," + rgbD2[2] + ")");
            if (tidD2 <= 0 || shD2 != 4 || sidD2 != (int)sd2.SlideID || rgbD2[2] <= rgbD2[0] + 60) fails++;

            // 在 sd2 右侧加绿色块并置底，把复制过来的玻璃挪到绿块上
            dynamic bgGreen = sd2.Shapes.AddShape(1, 520, 80, 380, 380);
            bgGreen.Name = "BG_GREEN"; bgGreen.Fill.ForeColor.RGB = 0x1EC814; bgGreen.Line.Visible = 0; // BGR -> RGB(20,200,30)
            while ((int)bgGreen.ZOrderPosition > 2) bgGreen.ZOrder(3);
            dynamic tgtD2 = null;
            for (int i = 1; i <= (int)sd2.Shapes.Count; i++)
                if ((int)sd2.Shapes[i].Id == tidD2) { tgtD2 = sd2.Shapes[i]; break; }
            if (tgtD2 != null) { tgtD2.Left = 580f; tgtD2.Top = 150f; }
            PumpIdle(3500);

            gd2 = null;
            for (int i = 1; i <= (int)sd2.Shapes.Count; i++)
            {
                var infTmp = ReadGlassTag(sd2.Shapes[i]);
                if (infTmp != null && TagInt(infTmp, "tid", 0) == tidD2) { gd2 = sd2.Shapes[i]; infD2 = infTmp; break; }
            }
            rcD2 = infD2 != null ? TagArr(infD2, "rect") : null;
            int[] rgbD2Move = rcD2 != null ? SampleSlideCardRgb(sd2, rcD2[0], rcD2[1], rcD2[2], rcD2[3], "d_move_green") : new int[] { 0, 0, 0 };
            Say("   挪到绿块后: RGB=(" + rgbD2Move[0] + "," + rgbD2Move[1] + "," + rgbD2Move[2] + ")");
            if (rgbD2Move[1] <= rgbD2Move[2] + 40 || rgbD2Move[1] <= rgbD2Move[0] + 40) fails++;

            // ===== 场景 E：跨页同时复制玻璃+目标到不同颜色背景 =====
            Say("== 场景 E：跨页复制玻璃+目标立刻更新为新背景 ==");
            app.ActiveWindow.View.GotoSlide(1);
            sd1.Shapes.Range(new int[] { (int)cardD.ZOrderPosition, (int)gd1.ZOrderPosition }).Copy();
            app.ActiveWindow.View.GotoSlide(2);
            sd2.Shapes.Paste();
            PumpIdle(3500);
            dynamic ge2 = null;
            for (int i = 1; i <= (int)sd2.Shapes.Count; i++)
            {
                var infTmp = ReadGlassTag(sd2.Shapes[i]);
                if (infTmp != null && TagInt(infTmp, "tid", 0) != tidD2) { ge2 = sd2.Shapes[i]; break; }
            }
            var infE2 = ge2 != null ? ReadGlassTag(ge2) : null;
            double[] rcE2 = infE2 != null ? TagArr(infE2, "rect") : null;
            int[] rgbE2 = rcE2 != null ? SampleSlideCardRgb(sd2, rcE2[0], rcE2[1], rcE2[2], rcE2[3], "e_both_blue") : new int[] { 0, 0, 0 };
            Say("   跨页双粘: RGB=(" + rgbE2[0] + "," + rgbE2[1] + "," + rgbE2[2] + ")");
            if (infE2 == null || TagInt(infE2, "tid", 0) <= 0 || rgbE2[2] <= rgbE2[0] + 60) fails++;

            // ===== 场景 F：同页复制（只复制玻璃 / 只复制透明目标）+ 背景改色 =====
            Say("== 场景 F：同页复制跨色移动 + 背景改色 ==");
            dynamic sd3 = pres2.Slides.Add(3, 12);
            app.ActiveWindow.View.GotoSlide(3);
            dynamic fRed = sd3.Shapes.AddShape(1, 0, 0, 480, 540);
            fRed.Name = "F_RED"; fRed.Fill.ForeColor.RGB = 0x1414DC; fRed.Line.Visible = 0;
            dynamic fGreen = sd3.Shapes.AddShape(1, 480, 0, 480, 540);
            fGreen.Name = "F_GREEN"; fGreen.Fill.ForeColor.RGB = 0x1EC814; fGreen.Line.Visible = 0;

            dynamic cardF = sd3.Shapes.AddShape(5, 80, 140, 200, 120);
            cardF.Name = "CardF"; cardF.Adjustments[1] = 0.20f;
            cardF.Fill.ForeColor.RGB = 0x222222; cardF.Line.Visible = 0;
            cardF.Select(); c.InsertWithApp(app); PumpIdle(1500);
            dynamic gf1 = FindGlass(sd3);
            int gf1Tid = TagInt(ReadGlassTag(gf1), "tid", 0);

            // F1: 同页只复制玻璃图片，挪到右半绿区
            gf1.Copy();
            dynamic pfGlass = sd3.Shapes.Paste()[1];
            pfGlass.Left = 560f; pfGlass.Top = 100f;
            PumpIdle(3500);
            dynamic gfCopy = null;
            for (int i = 1; i <= (int)sd3.Shapes.Count; i++)
            {
                var infTmp = ReadGlassTag(sd3.Shapes[i]);
                if (infTmp != null && TagInt(infTmp, "tid", 0) != gf1Tid) { gfCopy = sd3.Shapes[i]; break; }
            }
            var infF1 = gfCopy != null ? ReadGlassTag(gfCopy) : null;
            double[] rcF1 = infF1 != null ? TagArr(infF1, "rect") : null;
            int[] rgbF1 = rcF1 != null ? SampleSlideCardRgb(sd3, rcF1[0], rcF1[1], rcF1[2], rcF1[3], "f1_glass_green") : new int[] { 0, 0, 0 };
            Say("   F1 同页只粘玻璃移至绿区: RGB=(" + rgbF1[0] + "," + rgbF1[1] + "," + rgbF1[2] + ")");
            if (infF1 == null || TagInt(infF1, "tid", 0) <= 0 || rgbF1[1] <= rgbF1[0] + 40 || rgbF1[1] <= rgbF1[2] + 40) fails++;

            // F2: 同页只复制透明目标，挪到右半绿区下方
            cardF.Copy();
            dynamic pfTgt = sd3.Shapes.Paste()[1];
            pfTgt.Left = 560f; pfTgt.Top = 300f;
            PumpIdle(3500);
            dynamic gfTgtCopy = null;
            for (int i = 1; i <= (int)sd3.Shapes.Count; i++)
            {
                var infTmp = ReadGlassTag(sd3.Shapes[i]);
                if (infTmp != null && TagInt(infTmp, "tid", 0) == (int)pfTgt.Id) { gfTgtCopy = sd3.Shapes[i]; break; }
            }
            var infF2 = gfTgtCopy != null ? ReadGlassTag(gfTgtCopy) : null;
            double[] rcF2 = infF2 != null ? TagArr(infF2, "rect") : null;
            int[] rgbF2 = rcF2 != null ? SampleSlideCardRgb(sd3, rcF2[0], rcF2[1], rcF2[2], rcF2[3], "f2_tgt_green") : new int[] { 0, 0, 0 };
            Say("   F2 同页只粘目标移至绿区: RGB=(" + rgbF2[0] + "," + rgbF2[1] + "," + rgbF2[2] + ")");
            if (infF2 == null || rgbF2[1] <= rgbF2[0] + 40 || rgbF2[1] <= rgbF2[2] + 40) fails++;

            // F3: 把右半绿背景改色为黄色 (RGB 230,220,20 -> BGR 0x14DCE6)
            fGreen.Fill.ForeColor.RGB = 0x14DCE6;
            PumpIdle(3500);
            gfTgtCopy = null;
            for (int i = 1; i <= (int)sd3.Shapes.Count; i++)
            {
                var infTmp = ReadGlassTag(sd3.Shapes[i]);
                if (infTmp != null && TagInt(infTmp, "tid", 0) == (int)pfTgt.Id) { gfTgtCopy = sd3.Shapes[i]; break; }
            }
            infF2 = gfTgtCopy != null ? ReadGlassTag(gfTgtCopy) : null;
            rcF2 = infF2 != null ? TagArr(infF2, "rect") : null;
            int[] rgbF3 = rcF2 != null ? SampleSlideCardRgb(sd3, rcF2[0], rcF2[1], rcF2[2], rcF2[3], "f3_recolor_yellow") : new int[] { 0, 0, 0 };
            Say("   F3 背景改黄后: RGB=(" + rgbF3[0] + "," + rgbF3[1] + "," + rgbF3[2] + ")");
            if (rgbF3[0] <= 150 || rgbF3[1] <= 150 || rgbF3[2] >= 100) fails++;

            // 检查本次测试期间日志中是否有 recap Shape.Id : Object does not exist.
            if (File.Exists(logPath))
            {
                using (var fs = new FileStream(logPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    if (fs.Length > logLenBefore)
                    {
                        fs.Seek(logLenBefore, SeekOrigin.Begin);
                        using (var sr = new StreamReader(fs))
                        {
                            string tail = sr.ReadToEnd();
                            if (tail.Contains("Object does not exist"))
                            {
                                Say("   !! 日志出现 Object does not exist 异常");
                                fails++;
                            }
                        }
                    }
                }
            }

            Say(fails == 0 ? "COPYBUG PASS" : ("COPYBUG FAIL x" + fails));
            return fails == 0 ? 0 : 6;
        }

        private static int[] SampleSlideCardRgb(dynamic slide, double l, double t, double w, double h, string tag)
        {
            string png = Path.Combine(_out, "sample_" + tag + ".png");
            slide.Export(png, "PNG", 960, 540);
            using (var bmp = new Bitmap(png))
            {
                int x0 = Math.Max(0, (int)Math.Round(l + w * 0.25));
                int y0 = Math.Max(0, (int)Math.Round(t + h * 0.25));
                int x1 = Math.Min(bmp.Width - 1, (int)Math.Round(l + w * 0.75));
                int y1 = Math.Min(bmp.Height - 1, (int)Math.Round(t + h * 0.75));
                long sr = 0, sg = 0, sb = 0, cnt = 0;
                for (int y = y0; y <= y1; y += 3)
                    for (int x = x0; x <= x1; x += 3)
                    {
                        Color col = bmp.GetPixel(x, y);
                        sr += col.R; sg += col.G; sb += col.B; cnt++;
                    }
                if (cnt == 0) return new int[] { 0, 0, 0 };
                return new int[] { (int)(sr / cnt), (int)(sg / cnt), (int)(sb / cnt) };
            }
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
