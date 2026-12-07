using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using Microsoft.Win32;

namespace LiquidGlassAddin
{
    /// <summary>
    /// 自动读取 PowerPoint (Office 365/2019/2021) 当前主题（彩色/浅色/深灰/黑色/跟随系统），
    /// 提供与 PowerPoint「设置形状格式」任务窗格一致的 Fluent 配色与圆角绘制工具。
    /// </summary>
    internal sealed class OfficeTheme
    {
        public bool IsDark { get; private set; }

        public Color PaneBg { get; private set; }
        public Color CardBg { get; private set; }
        public Color CardBorder { get; private set; }
        public Color HeaderHover { get; private set; }
        public Color InputBg { get; private set; }
        public Color InputBorder { get; private set; }
        public Color InputBorderHover { get; private set; }
        public Color Accent { get; private set; }
        public Color AccentHover { get; private set; }
        public Color AccentSoft { get; private set; }
        public Color TextPri { get; private set; }
        public Color TextSec { get; private set; }
        public Color TextMuted { get; private set; }
        public Color TrackBg { get; private set; }
        public Color ThumbBg { get; private set; }
        public Color ThumbBorder { get; private set; }
        public Color Divider { get; private set; }
        public Color BtnBg { get; private set; }
        public Color BtnHover { get; private set; }
        public Color BtnBorder { get; private set; }

        private static OfficeTheme _cached;
        private static DateTime _cachedAt;

        public static OfficeTheme Current
        {
            get
            {
                if (_cached != null && (DateTime.UtcNow - _cachedAt).TotalSeconds < 5)
                    return _cached;
                _cached = Detect();
                _cachedAt = DateTime.UtcNow;
                return _cached;
            }
        }

        private static bool DetectDarkMode()
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Common"))
                {
                    if (k != null)
                    {
                        object v = k.GetValue("UI Theme");
                        if (v != null)
                        {
                            int theme = Convert.ToInt32(v);
                            // Office UI Theme: 0=Colorful, 3=DarkGray, 4=Black, 5=White, 6/7=UseSystem
                            if (theme == 3 || theme == 4) return true;
                            if (theme == 0 || theme == 5) return false;
                        }
                    }
                }
            }
            catch { }
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    if (k != null)
                    {
                        object v = k.GetValue("AppsUseLightTheme");
                        if (v != null && Convert.ToInt32(v) == 0) return true;
                    }
                }
            }
            catch { }
            return false;
        }

        public static float GetDpiScale()
        {
            try
            {
                using (var g = Graphics.FromHwnd(IntPtr.Zero))
                {
                    float sc = g.DpiX / 96f;
                    if (sc >= 0.75f && sc <= 4.0f) return sc;
                }
            }
            catch { }
            return 1f;
        }

        private static OfficeTheme Detect()
        {
            bool dark = DetectDarkMode();
            if (dark)
            {
                return new OfficeTheme
                {
                    IsDark = true,
                    PaneBg = Color.FromArgb(38, 38, 38),          // PowerPoint 深色任务窗格原底色
                    CardBg = Color.FromArgb(38, 38, 38),          // 与任务窗格底色统一，不突兀
                    CardBorder = Color.FromArgb(62, 62, 62),
                    HeaderHover = Color.FromArgb(52, 52, 52),
                    InputBg = Color.FromArgb(30, 30, 30),
                    InputBorder = Color.FromArgb(80, 80, 80),
                    InputBorderHover = Color.FromArgb(120, 120, 120),
                    Accent = Color.FromArgb(232, 111, 77),        // PowerPoint 深色模式暖橙强调色
                    AccentHover = Color.FromArgb(242, 132, 99),
                    AccentSoft = Color.FromArgb(64, 46, 42),
                    TextPri = Color.FromArgb(243, 243, 243),
                    TextSec = Color.FromArgb(186, 186, 186),
                    TextMuted = Color.FromArgb(140, 140, 140),
                    TrackBg = Color.FromArgb(84, 84, 84),
                    ThumbBg = Color.FromArgb(56, 56, 56),
                    ThumbBorder = Color.FromArgb(118, 118, 118),
                    Divider = Color.FromArgb(58, 58, 58),
                    BtnBg = Color.FromArgb(50, 50, 50),
                    BtnHover = Color.FromArgb(64, 64, 64),
                    BtnBorder = Color.FromArgb(82, 82, 82)
                };
            }
            return new OfficeTheme
            {
                IsDark = false,
                PaneBg = Color.FromArgb(243, 243, 243),           // PowerPoint 右侧任务窗格原色 (#F3F3F3)
                CardBg = Color.FromArgb(243, 243, 243),           // 去掉纯白卡片底，自然融入 PPT 界面
                CardBorder = Color.FromArgb(224, 224, 224),
                HeaderHover = Color.FromArgb(233, 232, 231),
                InputBg = Color.FromArgb(255, 255, 255),
                InputBorder = Color.FromArgb(204, 204, 204),
                InputBorderHover = Color.FromArgb(132, 130, 128),
                Accent = Color.FromArgb(196, 62, 28),             // PowerPoint 官方强调色 (#C43E1C)
                AccentHover = Color.FromArgb(169, 51, 21),
                AccentSoft = Color.FromArgb(250, 235, 230),
                TextPri = Color.FromArgb(36, 36, 36),
                TextSec = Color.FromArgb(97, 97, 97),
                TextMuted = Color.FromArgb(138, 136, 134),
                TrackBg = Color.FromArgb(210, 210, 210),
                ThumbBg = Color.FromArgb(255, 255, 255),
                ThumbBorder = Color.FromArgb(182, 182, 182),
                Divider = Color.FromArgb(224, 222, 220),
                BtnBg = Color.FromArgb(255, 255, 255),
                BtnHover = Color.FromArgb(237, 236, 235),
                BtnBorder = Color.FromArgb(204, 204, 204)
            };
        }

        public static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            var p = new GraphicsPath();
            float d = Math.Min(radius * 2f, Math.Min(r.Width, r.Height));
            if (d <= 0.5f) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }
}
