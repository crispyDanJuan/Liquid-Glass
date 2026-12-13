using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace LiquidGlassAddin
{
    /* =========================================================================
     *  现代 Office 365 / Fluent 2 风格参数控件组（原生融入 PowerPoint 右侧任务窗格）
     *  - GlassSlider：常驻真 TextBox 可随时打字输入 + Fluent 2 双层滑钮 + 双击复位 + 滚轮安全
     *  - CollapsibleSection：Office「设置形状格式」同款圆角卡片手风琴分组
     *  - TintSwatchBar：26px 大号圆角玻璃色板（2行×5列）+ 自动联动着色浓度
     *  - FluentButton：原生圆角扁平 / 主色按钮
     *  - ParamPane / ParamPaneHost (原生 UserControl ActiveX 宿主) / PaneForm
     * ========================================================================= */

    [ComVisible(false)]
    public class GlassSlider : Control
    {
        [DllImport("user32.dll")]
        private static extern IntPtr SetFocus(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        private int _min, _max = 100, _val;
        private int _defaultVal;
        private bool _hasDefault;
        private bool _drag, _hover, _trackHover, _editFocused;
        private readonly TextBox _edit;
        private bool _syncingText;
        private Font _fontCache;
        private float _fontDpi;

        public string Caption = "";
        public string Unit = "";
        public event EventHandler ValueChanged;

        internal static Color Surface { get { return OfficeTheme.Current.PaneBg; } }
        internal static Color Accent { get { return OfficeTheme.Current.Accent; } }
        internal static Color TextPri { get { return OfficeTheme.Current.TextPri; } }
        internal static Color TextSec { get { return OfficeTheme.Current.TextSec; } }
        internal static Color TrackC { get { return OfficeTheme.Current.TrackBg; } }
        internal static Color LineC { get { return OfficeTheme.Current.Divider; } }

        public GlassSlider()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            TabStop = true;
            BackColor = OfficeTheme.Current.CardBg;

            // 常驻真 TextBox：在 PowerPoint 原生 CustomTaskPane 里单击即可直接键盘输入数字
            _edit = new TextBox
            {
                BorderStyle = BorderStyle.None,
                TextAlign = HorizontalAlignment.Right,
                BackColor = OfficeTheme.Current.InputBg,
                ForeColor = OfficeTheme.Current.TextPri,
                TabStop = true,
                Text = "0"
            };
            _edit.Font = UiFont;
            _edit.MouseDown += (s, e) =>
            {
                try { SetFocus(_edit.Handle); } catch { }
            };
            _edit.GotFocus += (s, e) =>
            {
                _editFocused = true;
                try { _edit.SelectAll(); } catch { }
                Invalidate();
            };
            _edit.LostFocus += (s, e) =>
            {
                _editFocused = false;
                CommitEditText(true);
                Invalidate();
            };
            _edit.KeyDown += OnEditKeyDown;
            Controls.Add(_edit);
        }

        public int Min
        {
            get { return _min; }
            set { _min = value; if (_val < _min) { _val = _min; SyncEditText(); } Invalidate(); }
        }

        public int Max
        {
            get { return _max; }
            set { _max = value; if (_val > _max) { _val = _max; SyncEditText(); } Invalidate(); }
        }

        public int DefaultValue
        {
            get { return _defaultVal; }
            set { _defaultVal = value; _hasDefault = true; }
        }

        public bool Dragging { get { return _drag; } }

        public int Value
        {
            get { return _val; }
            set
            {
                int v = Math.Max(_min, Math.Min(_max, value));
                bool changed = (v != _val);
                _val = v;
                SyncEditText();
                if (!changed) return;
                Invalidate();
                var h = ValueChanged;
                if (h != null) h(this, EventArgs.Empty);
            }
        }

        private void SyncEditText()
        {
            if (_edit == null || _edit.IsDisposed || _syncingText) return;
            string s = _val.ToString();
            if (_edit.Text == s) return;
            _syncingText = true;
            try { _edit.Text = s; }
            finally { _syncingText = false; }
        }

        private float Sc
        {
            get
            {
                float sc = OfficeTheme.GetDpiScale();
                try { float d = DeviceDpi / 96f; if (d > sc) sc = d; } catch { }
                return sc;
            }
        }

        private Font UiFont
        {
            get
            {
                float sc = Sc;
                if (_fontCache == null || Math.Abs(_fontDpi - sc) > 0.01f)
                {
                    if (_fontCache != null) _fontCache.Dispose();
                    _fontCache = new Font("Microsoft YaHei UI", 8.75f);
                    _fontDpi = sc;
                }
                return _fontCache;
            }
        }

        private Rectangle ValueBoxRect
        {
            get
            {
                float sc = Sc;
                int bw = (int)Math.Round(76 * sc);
                int bh = Math.Max((int)Math.Round(24 * sc), (_edit != null ? _edit.PreferredHeight : 16) + (int)Math.Round(6 * sc));
                return new Rectangle(Width - bw, (int)Math.Round(1 * sc), bw, bh);
            }
        }

        private Rectangle TrackRect
        {
            get
            {
                float sc = Sc;
                int h = Math.Max(3, (int)Math.Round(4 * sc));
                int pad = (int)Math.Round(10 * sc);
                int topY = Math.Max(ValueBoxRect.Bottom + (int)Math.Round(7 * sc), Height - (int)Math.Round(11 * sc));
                return new Rectangle(pad, topY, Math.Max(1, Width - pad * 2), h);
            }
        }

        private int KnobX
        {
            get
            {
                var t = TrackRect;
                double f = _max > _min ? (double)(_val - _min) / (_max - _min) : 0;
                return (int)Math.Round(t.Left + t.Width * f);
            }
        }

        private void LayoutEditBox()
        {
            if (_edit == null || _edit.IsDisposed) return;
            var box = ValueBoxRect;
            float sc = Sc;
            int unitW = string.IsNullOrEmpty(Unit) ? (int)Math.Round(6 * sc) : (int)Math.Round(18 * sc);
            int padL = (int)Math.Round(5 * sc);
            int topPad = Math.Max(2, (box.Height - _edit.PreferredHeight) / 2);
            _edit.Font = UiFont;
            _edit.SetBounds(
                box.X + padL,
                box.Y + topPad,
                Math.Max(16, box.Width - padL - unitW),
                Math.Max(12, box.Height - topPad * 2));
        }

        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);
            LayoutEditBox();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutEditBox();
        }

        private void CommitEditText(bool apply)
        {
            if (apply)
            {
                string txt = _edit.Text.Trim();
                // 兼容用户带单位输入（如 "45%" 或 "20px"）
                if (!string.IsNullOrEmpty(Unit) && txt.EndsWith(Unit, StringComparison.OrdinalIgnoreCase))
                    txt = txt.Substring(0, txt.Length - Unit.Length).Trim();
                int parsed;
                if (int.TryParse(txt, out parsed))
                {
                    Value = parsed;
                    return;
                }
            }
            SyncEditText();
        }

        private void OnEditKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                CommitEditText(true);
                _edit.SelectAll();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.SuppressKeyPress = true;
                CommitEditText(false);
                _edit.SelectAll();
            }
            else if (e.KeyCode == Keys.Up)
            {
                e.SuppressKeyPress = true;
                int step = (ModifierKeys & Keys.Shift) != 0 ? 10 : 1;
                Value = _val + step;
                _edit.SelectAll();
            }
            else if (e.KeyCode == Keys.Down)
            {
                e.SuppressKeyPress = true;
                int step = (ModifierKeys & Keys.Shift) != 0 ? 10 : 1;
                Value = _val - step;
                _edit.SelectAll();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            var th = OfficeTheme.Current;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.Clear(BackColor);

            float sc = Sc;
            var f = UiFont;
            var box = ValueBoxRect;
            bool hot = _hover || _drag || _editFocused || Focused;

            /* 1. 右上角 Fluent 圆角数值输入框外框 + 右侧单位 */
            using (var path = OfficeTheme.RoundRect(new RectangleF(box.X + 0.5f, box.Y + 0.5f, box.Width - 1f, box.Height - 1f), 4f * sc))
            {
                using (var b = new SolidBrush(th.InputBg))
                    g.FillPath(b, path);
                Color bdr = _editFocused ? th.Accent : (hot ? th.InputBorderHover : th.InputBorder);
                using (var p = new Pen(bdr, 1f))
                    g.DrawPath(p, path);
            }
            if (_editFocused)
            {
                using (var p = new Pen(th.Accent, Math.Max(1.5f, 2f * sc)))
                    g.DrawLine(p, box.X + 3f * sc, box.Bottom - 1f, box.Right - 3f * sc, box.Bottom - 1f);
            }
            if (!string.IsNullOrEmpty(Unit))
            {
                int uw = (int)Math.Round(18 * sc);
                var unitRect = new Rectangle(box.Right - uw, box.Y, uw - (int)(3 * sc), box.Height);
                TextRenderer.DrawText(g, Unit, f, unitRect, th.TextSec,
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
            }

            /* 2. 左侧参数名称 */
            var capRect = new Rectangle(0, box.Y, Math.Max(1, box.Left - (int)(8 * sc)), box.Height);
            TextRenderer.DrawText(g, Caption, f, capRect, th.TextPri,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);

            /* 3. Fluent 2 轨道 */
            var t = TrackRect;
            using (var path = OfficeTheme.RoundRect(new RectangleF(t.Left, t.Top, t.Width, t.Height), t.Height * 0.5f))
            using (var bTrack = new SolidBrush(th.TrackBg))
                g.FillPath(bTrack, path);

            int kx = KnobX;
            int fw = Math.Max(0, kx - t.Left);
            if (fw > 0)
            {
                using (var path = OfficeTheme.RoundRect(new RectangleF(t.Left, t.Top, Math.Max(fw, t.Height), t.Height), t.Height * 0.5f))
                using (var bFill = new SolidBrush(_drag ? th.AccentHover : th.Accent))
                    g.FillPath(bFill, path);
            }

            /* 4. Fluent 2 双层圆钮 */
            float kr = 7f * sc;
            float cy = t.Top + t.Height * 0.5f;
            using (var sh = new SolidBrush(Color.FromArgb(th.IsDark ? 65 : 22, 0, 0, 0)))
                g.FillEllipse(sh, kx - kr - 0.5f, cy - kr + 1f * sc, (kr + 0.5f) * 2f, (kr + 0.5f) * 2f);
            using (var bOut = new SolidBrush(th.ThumbBg))
            using (var pOut = new Pen((_trackHover || _drag) ? th.Accent : th.ThumbBorder, 1f * sc))
            {
                var rOut = new RectangleF(kx - kr, cy - kr, kr * 2f, kr * 2f);
                g.FillEllipse(bOut, rOut);
                g.DrawEllipse(pOut, rOut);
            }
            float innerR = (_drag ? 4.3f : (_trackHover ? 3.8f : 3.0f)) * sc;
            using (var bIn = new SolidBrush(_drag ? th.AccentHover : th.Accent))
                g.FillEllipse(bIn, kx - innerR, cy - innerR, innerR * 2f, innerR * 2f);
        }

        private void SetFromX(int x)
        {
            var t = TrackRect;
            double f = (double)(x - t.Left) / Math.Max(1, t.Width);
            f = Math.Max(0, Math.Min(1, f));
            Value = (int)Math.Round(_min + (_max - _min) * f);
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); _hover = true; Invalidate(); }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = false;
            _trackHover = false;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;

            var box = ValueBoxRect;
            if (box.Contains(e.Location))
            {
                try { SetFocus(_edit.Handle); _edit.SelectAll(); } catch { }
                return;
            }

            if (e.Y >= box.Bottom - 2)
            {
                try { SetFocus(Handle); } catch { Focus(); }
                _drag = true;
                Capture = true;
                SetFromX(e.X);
                Invalidate();
            }
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            var box = ValueBoxRect;
            if (e.Y <= box.Bottom && !box.Contains(e.Location) && _hasDefault)
            {
                Value = _defaultVal;
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_drag) { SetFromX(e.X); return; }
            var box = ValueBoxRect;
            bool onTrack = e.Y >= box.Bottom - 2;
            Cursor = box.Contains(e.Location) ? Cursors.IBeam : (onTrack ? Cursors.Hand : Cursors.Default);
            if (onTrack != _trackHover) { _trackHover = onTrack; Invalidate(); }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_drag) { _drag = false; Capture = false; Invalidate(); }
        }

        protected override void OnMouseCaptureChanged(EventArgs e)
        {
            base.OnMouseCaptureChanged(e);
            if (_drag) { _drag = false; Invalidate(); }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if ((ModifierKeys & Keys.Control) != 0)
            {
                Value = _val + Math.Sign(e.Delta) * Math.Max(1, (_max - _min) / 40);
                var hme = e as HandledMouseEventArgs;
                if (hme != null) hme.Handled = true;
                return;
            }
            Control p = Parent;
            while (p != null)
            {
                var sp = p as ScrollableControl;
                if (sp != null && sp.AutoScroll)
                {
                    IntPtr wp = (IntPtr)((e.Delta << 16) & unchecked((int)0xFFFF0000));
                    SendMessage(sp.Handle, 0x020A, wp, IntPtr.Zero);
                    var hme = e as HandledMouseEventArgs;
                    if (hme != null) hme.Handled = true;
                    return;
                }
                p = p.Parent;
            }
            base.OnMouseWheel(e);
        }

        protected override bool IsInputKey(Keys keyData)
        {
            if (keyData == Keys.Left || keyData == Keys.Right || keyData == Keys.Up || keyData == Keys.Down ||
                keyData == Keys.Home || keyData == Keys.End || keyData == Keys.PageUp || keyData == Keys.PageDown)
                return true;
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            int step = (ModifierKeys & Keys.Shift) != 0 ? 10 : 1;
            if (e.KeyCode == Keys.Left || e.KeyCode == Keys.Down) { Value = _val - step; e.Handled = true; }
            else if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Up) { Value = _val + step; e.Handled = true; }
            else if (e.KeyCode == Keys.PageDown) { Value = _val - Math.Max(5, (_max - _min) / 10); e.Handled = true; }
            else if (e.KeyCode == Keys.PageUp) { Value = _val + Math.Max(5, (_max - _min) / 10); e.Handled = true; }
            else if (e.KeyCode == Keys.Home) { Value = _min; e.Handled = true; }
            else if (e.KeyCode == Keys.End) { Value = _max; e.Handled = true; }
        }

        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _fontCache != null) { _fontCache.Dispose(); _fontCache = null; }
            base.Dispose(disposing);
        }
    }

    /// <summary>Fluent 圆角按钮（支持主色/次要/幽灵三种风格）。</summary>
    [ComVisible(false)]
    internal sealed class FluentButton : Control
    {
        private bool _hover, _down;
        private Font _font;
        public bool Primary { get; set; }
        public bool Ghost { get; set; }

        public FluentButton()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            Cursor = Cursors.Hand;
            _font = new Font("Microsoft YaHei UI", 8.75f);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            var th = OfficeTheme.Current;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            Color parentBg = (Parent != null && Parent.BackColor.A == 255) ? Parent.BackColor : th.CardBg;
            g.Clear(parentBg);

            float sc = OfficeTheme.GetDpiScale();
            try { float d = DeviceDpi / 96f; if (d > sc) sc = d; } catch { }

            Color bg, fg, bdr;
            if (Primary)
            {
                bg = _down ? th.AccentHover : (_hover ? th.AccentHover : th.Accent);
                fg = Color.White;
                bdr = bg;
            }
            else if (Ghost)
            {
                bg = (_hover || _down) ? th.HeaderHover : parentBg;
                fg = _hover ? th.Accent : th.TextSec;
                bdr = Color.Transparent;
            }
            else
            {
                bg = (_hover || _down) ? th.BtnHover : th.BtnBg;
                fg = th.TextPri;
                bdr = _hover ? th.InputBorderHover : th.BtnBorder;
            }

            var rf = new RectangleF(0.5f, 0.5f, Width - 1f, Height - 1f);
            using (var path = OfficeTheme.RoundRect(rf, 4f * sc))
            {
                using (var br = new SolidBrush(bg)) g.FillPath(br, path);
                if (bdr != Color.Transparent)
                {
                    using (var pen = new Pen(bdr, 1f)) g.DrawPath(pen, path);
                }
            }
            TextRenderer.DrawText(g, Text, _font, ClientRectangle, fg,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); _hover = true; Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); _hover = false; _down = false; Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (e.Button == MouseButtons.Left) { _down = true; Invalidate(); } }
        protected override void OnMouseUp(MouseEventArgs e) { base.OnMouseUp(e); _down = false; Invalidate(); }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _font != null) { _font.Dispose(); _font = null; }
            base.Dispose(disposing);
        }
    }

    /// <summary>玻璃着色色板：26px 大号圆角色块（2行×5列，9 个鲜明玻璃色调 + 显眼自定义取色按钮）。</summary>
    [ComVisible(false)]
    internal sealed class TintSwatchBar : Control
    {
        private static readonly Color[] Presets = new Color[]
        {
            Color.FromArgb(255, 255, 255), // 纯净白
            Color.FromArgb(126, 200, 255), // 冰川蓝
            Color.FromArgb(36, 98, 186),   // 深海蓝
            Color.FromArgb(26, 32, 46),    // 烟熏黑
            Color.FromArgb(148, 162, 182), // 液态银
            Color.FromArgb(245, 176, 65),  // 暖琥珀
            Color.FromArgb(66, 204, 176),  // 翡翠青
            Color.FromArgb(244, 128, 168), // 樱花粉
            Color.FromArgb(155, 136, 255), // 紫罗兰
        };

        private double[] _rgb = new double[] { 1, 1, 1 };
        private int _hoverIdx = -1;
        private Font _font, _fCheck;

        public event EventHandler ColorChanged;

        public TintSwatchBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Hand;
            _font = new Font("Microsoft YaHei UI", 8.75f);
            _fCheck = new Font("Segoe UI", 9.5f, FontStyle.Bold);
        }

        public double[] Rgb
        {
            get { return new double[] { _rgb[0], _rgb[1], _rgb[2] }; }
            set
            {
                if (value == null || value.Length < 3) return;
                _rgb = new double[] { Clamp01(value[0]), Clamp01(value[1]), Clamp01(value[2]) };
                Invalidate();
            }
        }

        public bool IsNearWhite
        {
            get { return _rgb[0] > 0.94 && _rgb[1] > 0.94 && _rgb[2] > 0.94; }
        }

        private static double Clamp01(double v) { return v < 0 ? 0 : (v > 1 ? 1 : v); }

        private Color CurrentColor
        {
            get
            {
                return Color.FromArgb(
                    (int)Math.Round(Clamp01(_rgb[0]) * 255),
                    (int)Math.Round(Clamp01(_rgb[1]) * 255),
                    (int)Math.Round(Clamp01(_rgb[2]) * 255));
            }
        }

        private float Sc
        {
            get
            {
                float sc = OfficeTheme.GetDpiScale();
                try { float d = DeviceDpi / 96f; if (d > sc) sc = d; } catch { }
                return sc;
            }
        }

        private RectangleF SwatchRect(int index)
        {
            float sc = Sc;
            const int cols = 5;
            int row = index / cols;
            int col = index % cols;
            float gap = 8f * sc;
            float avail = Math.Max(160f * sc, Width - 4f * sc);
            float cellW = Math.Min(42f * sc, (avail - gap * (cols - 1)) / cols);
            float cellH = 26f * sc;
            float top = Math.Max(26f * sc, (_font != null ? _font.Height : 16) + 10f * sc);
            return new RectangleF(2f * sc + col * (cellW + gap), top + row * (cellH + gap), cellW, cellH);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            var th = OfficeTheme.Current;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.Clear(BackColor);

            float sc = Sc;
            Color cur = CurrentColor;
            string hex = string.Format("#{0:X2}{1:X2}{2:X2}", cur.R, cur.G, cur.B);
            int rowH = Math.Max((int)Math.Round(22 * sc), _font.Height + 4);
            int hexW = Math.Max((int)Math.Round(78 * sc), TextRenderer.MeasureText("#FFFFFF", _font).Width + 8);
            var titleRect = new Rectangle(0, 0, Math.Max(1, Width - hexW), rowH);
            var hexRect = new Rectangle(Width - hexW, 0, hexW, rowH);
            TextRenderer.DrawText(g, "玻璃颜色", _font, titleRect, th.TextPri,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
            TextRenderer.DrawText(g, hex, _font, hexRect, th.TextSec,
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);

            int matched = -1;
            for (int i = 0; i < Presets.Length; i++)
            {
                if (Math.Abs(Presets[i].R - cur.R) <= 5 && Math.Abs(Presets[i].G - cur.G) <= 5 && Math.Abs(Presets[i].B - cur.B) <= 5)
                    matched = i;
            }

            for (int i = 0; i <= Presets.Length; i++)
            {
                var r = SwatchRect(i);
                bool isCustomBtn = (i == Presets.Length);
                bool active = isCustomBtn ? (matched < 0) : (matched == i);
                bool hot = (_hoverIdx == i);
                Color fill = isCustomBtn ? (matched < 0 ? cur : th.BtnBg) : Presets[i];
                int lum = (fill.R * 299 + fill.G * 587 + fill.B * 114) / 1000;
                Color fgOnFill = lum < 140 ? Color.White : Color.FromArgb(40, 40, 40);

                if (active || hot)
                {
                    var ring = RectangleF.Inflate(r, 2f * sc, 2f * sc);
                    using (var rp = OfficeTheme.RoundRect(ring, 6f * sc))
                    using (var p = new Pen(active ? th.Accent : th.InputBorderHover, active ? 2f * sc : 1.2f * sc))
                        g.DrawPath(p, rp);
                }

                using (var path = OfficeTheme.RoundRect(r, 5f * sc))
                {
                    using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                    using (var p = new Pen(th.InputBorder, 1f)) g.DrawPath(p, path);
                }

                if (isCustomBtn)
                {
                    TextRenderer.DrawText(g, "+", _fCheck, Rectangle.Round(r), fgOnFill,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                }
                else if (active)
                {
                    TextRenderer.DrawText(g, "\u2713", _fCheck, Rectangle.Round(r), fgOnFill,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                }
            }
        }

        private int HitTest(Point pt)
        {
            for (int i = 0; i <= Presets.Length; i++)
            {
                var r = RectangleF.Inflate(SwatchRect(i), 2, 2);
                if (r.Contains(pt)) return i;
            }
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int idx = HitTest(e.Location);
            if (idx != _hoverIdx) { _hoverIdx = idx; Invalidate(); }
        }

        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); _hoverIdx = -1; Invalidate(); }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            int idx = HitTest(e.Location);
            if (idx < 0) return;
            Color chosen;
            if (idx < Presets.Length)
            {
                chosen = Presets[idx];
            }
            else
            {
                using (var dlg = new ColorDialog { FullOpen = true, Color = CurrentColor })
                {
                    if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
                    chosen = dlg.Color;
                }
            }
            _rgb = new double[] { chosen.R / 255.0, chosen.G / 255.0, chosen.B / 255.0 };
            Invalidate();
            var h = ColorChanged;
            if (h != null) h(this, EventArgs.Empty);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_font != null) { _font.Dispose(); _font = null; }
                if (_fCheck != null) { _fCheck.Dispose(); _fCheck = null; }
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>Office 365「设置形状格式」同款可折叠圆角卡片分组。</summary>
    [ComVisible(false)]
    internal sealed class CollapsibleSection : Panel
    {
        private readonly Panel _header;
        private readonly TableLayoutPanel _content;
        private readonly Font _fTitle;
        private bool _collapsed;
        private bool _hover;
        private readonly string _title;

        public CollapsibleSection(string title, bool startCollapsed = false)
        {
            _title = title;
            _collapsed = startCollapsed;
            _fTitle = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
            DoubleBuffered = true;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            var th = OfficeTheme.Current;
            BackColor = th.PaneBg;
            float sc = Sc;
            Padding = new Padding(0, 0, 0, (int)Math.Round(6 * sc));
            Margin = new Padding(0, 0, 0, (int)Math.Round(4 * sc));

            _header = new Panel
            {
                Dock = DockStyle.Top,
                Height = Math.Max((int)Math.Round(34 * sc), _fTitle.Height + (int)Math.Round(14 * sc)),
                BackColor = Color.Transparent,
                Cursor = Cursors.Hand
            };
            _header.Paint += OnHeaderPaint;
            _header.MouseEnter += delegate { _hover = true; _header.Invalidate(); };
            _header.MouseLeave += delegate { _hover = false; _header.Invalidate(); };
            _header.Click += delegate { Toggle(); };

            _content = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = th.PaneBg,
                Padding = new Padding((int)Math.Round(6 * sc), (int)Math.Round(4 * sc), (int)Math.Round(6 * sc), (int)Math.Round(8 * sc)),
                Visible = !_collapsed
            };
            _content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            Controls.Add(_content);
            Controls.Add(_header);
        }

        private float Sc
        {
            get
            {
                float sc = OfficeTheme.GetDpiScale();
                try { float d = DeviceDpi / 96f; if (d > sc) sc = d; } catch { }
                return sc;
            }
        }

        public void AddRow(Control c)
        {
            int row = _content.RowCount++;
            _content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            c.Dock = DockStyle.Fill;
            _content.Controls.Add(c, 0, row);
        }

        public void Toggle()
        {
            _collapsed = !_collapsed;
            _content.Visible = !_collapsed;
            _header.Invalidate();
            Invalidate();
            PerformLayout();
        }

        private void OnHeaderPaint(object sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            var th = OfficeTheme.Current;
            float sc = Sc;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;

            g.Clear(_hover ? th.HeaderHover : th.CardBg);

            float cx = 14f * sc;
            float cy = _header.Height * 0.5f;
            float sz = 3.2f * sc;
            using (var p = new Pen(th.TextSec, 1.4f * sc) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                if (_collapsed)
                {
                    g.DrawLine(p, cx - sz * 0.5f, cy - sz, cx + sz * 0.6f, cy);
                    g.DrawLine(p, cx + sz * 0.6f, cy, cx - sz * 0.5f, cy + sz);
                }
                else
                {
                    g.DrawLine(p, cx - sz, cy - sz * 0.4f, cx, cy + sz * 0.6f);
                    g.DrawLine(p, cx, cy + sz * 0.6f, cx + sz, cy - sz * 0.4f);
                }
            }

            var tr = new Rectangle((int)Math.Round(26 * sc), 0, Math.Max(1, _header.Width - (int)Math.Round(34 * sc)), _header.Height);
            TextRenderer.DrawText(g, _title, _fTitle, tr, th.TextPri,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);

            if (!_collapsed)
            {
                using (var p = new Pen(th.Divider, 1f))
                    g.DrawLine(p, (int)(12 * sc), _header.Height - 1, _header.Width - (int)(12 * sc), _header.Height - 1);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var th = OfficeTheme.Current;
            using (var p = new Pen(th.Divider, 1f))
                e.Graphics.DrawLine(p, 0, Height - 1, Width, Height - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _fTitle != null) _fTitle.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>参数面板本体：原生融入 PowerPoint 主题与 Fluent 2 任务窗格设计。</summary>
    [ComVisible(false)]
    public class ParamPane : UserControl
    {
        private class Def
        {
            public string Key, Label, Unit, Tip;
            public int Min, Max;
            public double Scale = 1;
            public Func<double, int> ToUi;
            public Func<int, double> FromUi;
        }

        private readonly Dictionary<string, GlassSlider> _bars = new Dictionary<string, GlassSlider>();
        private readonly Dictionary<string, Def> _defs = new Dictionary<string, Def>();
        private readonly Panel _body;
        private readonly TableLayoutPanel _stack;
        private readonly ComboBox _mat;
        private readonly TintSwatchBar _tintBar;
        private readonly Label _status;
        private readonly Panel _statusDot;
#if !STATIC_ONLY
        private readonly FluentButton _btnReAnim;
#endif
        private readonly ToolTip _tip;
        private readonly System.Windows.Forms.Timer _debounce, _pump, _sync;
        private readonly Font _fBase, _fBold, _fSmall, _fMark;

        private const string CustomName = "自定义";
        private GlassParams _seed = Materials.Get("标准玻璃");
        private string _curMaterial = "标准玻璃";
        private bool _custom;
        private bool _suspend;
        private bool _dirty;
        private int _loadedId = -1;
        private float _sc = 1f;

        private static readonly Dictionary<string, Color> MaterialSwatches = new Dictionary<string, Color>(StringComparer.Ordinal)
        {
            { "标准玻璃", Color.FromArgb(232, 240, 248) },
            { "磨砂玻璃", Color.FromArgb(224, 228, 234) },
            { "水晶高透", Color.FromArgb(242, 249, 255) },
            { "烟熏深色", Color.FromArgb(42, 48, 64) },
            { "胶囊按钮", Color.FromArgb(220, 232, 246) },
            { "白雾面板", Color.FromArgb(247, 247, 249) },
            { "冰晶",     Color.FromArgb(196, 226, 252) },
            { "液态金属", Color.FromArgb(156, 168, 184) },
            { "玻璃砖",   Color.FromArgb(210, 224, 236) },
        };

        public ParamPane()
        {
            _sc = OfficeTheme.GetDpiScale();
            try { float d = DeviceDpi / 96f; if (d > _sc) _sc = d; } catch { }

            var th = OfficeTheme.Current;
            _fBase = new Font("Microsoft YaHei UI", 8.75f);
            _fBold = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
            _fSmall = new Font("Microsoft YaHei UI", 8.25f);
            _fMark = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            _tip = new ToolTip { InitialDelay = 450, ReshowDelay = 200 };

            BackColor = th.PaneBg;
            ForeColor = th.TextPri;
            Font = _fBase;
            DoubleBuffered = true;

            /* ---- 1. 顶部：预设材质区（与 PPT 任务窗格统一底色 + 底部细分隔线） ---- */
            var topGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 2,
                BackColor = th.PaneBg,
                Padding = new Padding(S(14), S(12), S(14), S(12))
            };
            topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            topGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            topGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            topGrid.Paint += (s, e) =>
            {
                using (var p = new Pen(th.Divider, 1f))
                    e.Graphics.DrawLine(p, 0, topGrid.Height - 1, topGrid.Width, topGrid.Height - 1);
            };

            var cap = new Label
            {
                Text = "预设样式",
                AutoSize = true,
                Font = _fBold,
                ForeColor = th.TextPri,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(2), 0, S(6)),
                BackColor = th.PaneBg
            };

            int resetW = Math.Max(S(72), TextRenderer.MeasureText("恢复默认", _fBase).Width + S(18));
            int resetH = Math.Max(S(24), _fBase.Height + S(8));
            var reset = new FluentButton
            {
                Text = "恢复默认",
                Ghost = true,
                Width = resetW,
                Height = resetH,
                Margin = new Padding(0, 0, 0, S(4)),
                Anchor = AnchorStyles.Right | AnchorStyles.Top
            };
            reset.Click += delegate
            {
                string name = _curMaterial;
                if (string.IsNullOrEmpty(name) || !Materials.All.ContainsKey(name)) name = "标准玻璃";
                SyncFrom(Materials.Get(name));
                Restart();
            };

            _mat = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                FlatStyle = FlatStyle.Flat,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = Math.Max(S(26), _fBase.Height + S(8)),
                Font = _fBase,
                Margin = new Padding(0, S(2), 0, 0),
                BackColor = th.InputBg,
                ForeColor = th.TextPri
            };
            foreach (var k in Materials.All.Keys) _mat.Items.Add(k);
            _mat.Items.Add(CustomName);
            _mat.DrawItem += DrawMaterialItem;
            _mat.SelectedIndexChanged += (s, e) => { if (!_suspend) ApplyMaterial(); };

            topGrid.Controls.Add(cap, 0, 0);
            topGrid.Controls.Add(reset, 1, 0);
            topGrid.Controls.Add(_mat, 0, 1);
            topGrid.SetColumnSpan(_mat, 2);

            var topWrap = new Panel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = th.PaneBg
            };
            topWrap.Controls.Add(topGrid);

            /* ---- 2. 中间：可折叠手风琴分组卡片滚动区 ---- */
            _body = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = th.PaneBg,
                Padding = new Padding(S(12), S(6), S(12), S(8))
            };
            _stack = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = th.PaneBg,
                Padding = new Padding(0)
            };
            _stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            _body.Controls.Add(_stack);

            /* ---- 3. 底部：现代操作与状态栏 ---- */
            var foot = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = th.CardBg,
                Padding = new Padding(S(12), S(8), S(12), S(8))
            };
            foot.Paint += (s, e) =>
            {
                using (var p = new Pen(th.Divider, 1f))
                    e.Graphics.DrawLine(p, 0, 0, foot.Width, 0);
            };

            _statusDot = new Panel
            {
                Width = S(7),
                Height = S(7),
                BackColor = Color.FromArgb(46, 160, 67),
                Anchor = AnchorStyles.Left
            };
            _statusDot.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.Clear(th.CardBg);
                using (var b = new SolidBrush(_statusDot.BackColor))
                    e.Graphics.FillEllipse(b, 0, 0, _statusDot.Width - 1, _statusDot.Height - 1);
            };

            _status = new Label
            {
                Text = "就绪",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = th.TextSec,
                Font = _fSmall,
                AutoEllipsis = true,
                BackColor = th.CardBg
            };

            int footBtnH = Math.Max(S(30), _fBase.Height + S(12));
#if !STATIC_ONLY
            _btnReAnim = new FluentButton
            {
                Text = "更新视频",
                Primary = true,
                Width = Math.Max(S(80), TextRenderer.MeasureText("更新视频", _fBase).Width + S(22)),
                Height = footBtnH,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 0, S(6), 0),
                Visible = false
            };
            _btnReAnim.Click += delegate
            {
                try
                {
                    SetStatus("正在重新生成视频…", true);
                    Connect.ReRecordSelectedVideo();
                    SetStatus("视频已更新", false);
                }
                catch (Exception ex) { SetStatus("失败：" + ex.Message, false); }
            };
#endif

            var btnRecap = new FluentButton
            {
                Text = "刷新背景",
                Width = Math.Max(S(80), TextRenderer.MeasureText("刷新背景", _fBase).Width + S(22)),
                Height = footBtnH,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };
            btnRecap.Click += delegate
            {
                try
                {
                    SetStatus("正在刷新背景…", true);
                    Connect.UpdateCurrent();
                    SetStatus("背景已刷新", false);
                }
                catch (Exception ex) { SetStatus("刷新失败：" + ex.Message, false); }
            };

            var btnBox = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                Dock = DockStyle.Right,
                BackColor = th.CardBg,
                Margin = new Padding(0)
            };
            btnBox.Controls.Add(btnRecap);
#if !STATIC_ONLY
            btnBox.Controls.Add(_btnReAnim);
#endif

            var statusBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                RowCount = 1,
                BackColor = th.CardBg
            };
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(14)));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.Controls.Add(_statusDot, 0, 0);
            statusBar.Controls.Add(_status, 1, 0);
            statusBar.Controls.Add(btnBox, 2, 0);
            foot.Controls.Add(statusBar);

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = th.PaneBg
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, Math.Max(S(50), footBtnH + S(18))));
            root.Controls.Add(topWrap, 0, 0);
            root.Controls.Add(_body, 0, 1);
            root.Controls.Add(foot, 0, 2);
            Controls.Add(root);

            _tintBar = new TintSwatchBar
            {
                Height = Math.Max(S(96), _fBase.Height + S(78)),
                Margin = new Padding(0, S(6), 0, S(4)),
                BackColor = th.PaneBg
            };
            _tintBar.ColorChanged += delegate
            {
                if (_suspend) return;
                // 选了鲜明色彩但着色浓度过低（如默认的 4%~7%）时，自动提升到 24%，让用户立刻看见彩色玻璃效果
                if (!_tintBar.IsNearWhite && _bars.ContainsKey("tint") && _bars["tint"].Value < 18)
                {
                    _suspend = true;
                    try { _bars["tint"].Value = 24; }
                    finally { _suspend = false; }
                    SetStatus("已联动提升着色浓度至 24%", false);
                }
                MarkCustom();
                Restart();
            };

            BuildSections();

            _debounce = new System.Windows.Forms.Timer { Interval = 90 };
            _debounce.Tick += (s, e) => { _debounce.Stop(); if (!Connect.Busy) Fire(); };

            _pump = new System.Windows.Forms.Timer { Interval = 50 };
            _pump.Tick += (s, e) =>
            {
                if (Connect.Busy) return;
                Connect.PumpLive();
                if (_dirty && !_debounce.Enabled && !Connect.LiveBusy) _debounce.Start();
            };

            _sync = new System.Windows.Forms.Timer { Interval = 650 };
            _sync.Tick += (s, e) => SyncSelection();

            Connect.LiveApplied += OnLiveApplied;

            _pump.Start();
            _sync.Start();
        }

        private void OnLiveApplied(string msg)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try
            {
                if (InvokeRequired) BeginInvoke(new Action(() => SetStatus(msg, false)));
                else SetStatus(msg, false);
            }
            catch { }
        }

        private void SetStatus(string text, bool busy)
        {
            if (_status == null || _status.IsDisposed) return;
            _status.Text = text;
            _statusDot.BackColor = busy ? OfficeTheme.Current.Accent : Color.FromArgb(46, 160, 67);
            _statusDot.Invalidate();
        }

        private void DrawMaterialItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            var th = OfficeTheme.Current;
            bool sel = (e.State & DrawItemState.Selected) != 0;
            bool isEdit = (e.State & DrawItemState.ComboBoxEdit) != 0;

            Color bg = isEdit ? th.InputBg : (sel ? th.AccentSoft : th.CardBg);
            using (var b = new SolidBrush(bg))
                e.Graphics.FillRectangle(b, e.Bounds);

            string txt = Convert.ToString(_mat.Items[e.Index]);
            bool isCustomItem = string.Equals(txt, CustomName, StringComparison.Ordinal);
            bool mark = !_custom && string.Equals(txt, _curMaterial, StringComparison.Ordinal);

            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            int x = e.Bounds.X + S(6);
            int sw = S(13);
            int sy = e.Bounds.Y + (e.Bounds.Height - sw) / 2;

            Color swCol;
            if (!MaterialSwatches.TryGetValue(txt, out swCol)) swCol = th.Accent;
            using (var path = OfficeTheme.RoundRect(new RectangleF(x, sy, sw, sw), 3f * _sc))
            {
                using (var b = new SolidBrush(swCol)) e.Graphics.FillPath(b, path);
                using (var p = new Pen(th.InputBorder, 1f)) e.Graphics.DrawPath(p, path);
            }

            int tx = x + sw + S(8);
            int rightReserve = mark && !isEdit ? S(22) : S(6);
            var tr = new Rectangle(tx, e.Bounds.Y, Math.Max(1, e.Bounds.Right - tx - rightReserve), e.Bounds.Height);
            TextRenderer.DrawText(e.Graphics, txt, _fBase, tr,
                isCustomItem ? th.TextSec : th.TextPri,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);

            if (mark && !isEdit)
            {
                var mr = new Rectangle(e.Bounds.Right - S(20), e.Bounds.Y, S(16), e.Bounds.Height);
                TextRenderer.DrawText(e.Graphics, "\u2713", _fMark, mr, th.Accent,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }
        }

        private int S(double v) { return (int)Math.Round(v * _sc); }

        private static Def D(string key, string label, int min, int max, double scale = 1, string unit = "", string tip = "")
        {
            return new Def { Key = key, Label = label, Min = min, Max = max, Scale = scale, Unit = unit, Tip = tip };
        }

        private static Def DRefract()
        {
            // 非线性感知曲线：0~100% 映射为实际折射系数 0~2.0 (gamma=1.85)，小百分比变化平滑细腻、高段不过早饱和
            return new Def
            {
                Key = "refract",
                Label = "折射力度",
                Min = 0,
                Max = 100,
                Scale = 1,
                Unit = "%",
                Tip = "玻璃边缘把背景折弯的程度，数值越大扭曲越明显（双击名字恢复默认）",
                ToUi = actual =>
                {
                    double clamped = Math.Max(0.0, Math.Min(2.0, actual));
                    return (int)Math.Round(100.0 * Math.Pow(clamped / 2.0, 1.0 / 1.85));
                },
                FromUi = pct =>
                {
                    double t = Math.Max(0.0, Math.Min(1.0, pct / 100.0));
                    return 2.0 * Math.Pow(t, 1.85);
                }
            };
        }

        private void BuildSections()
        {
            AddSection("边缘与透明", false,
                D("bezel", "弧边宽度", 0, 120, 1, "px", "玻璃边缘弯曲的那一圈有多宽（双击名字恢复默认）"),
                DRefract(),
                D("thickness", "玻璃厚度", 0, 160, 1, "", "玻璃看起来有多厚，越厚边缘弯折和立体感越强"),
                D("mag", "画面缩放", -60, 80, 0.001, "%", "透过玻璃看到的背景放大或缩小（正数放大，负数缩小）"),
                D("blur", "背景模糊", 0, 60, 1, "px", "玻璃后面背景的模糊程度，0 表示完全清晰透明"),
                D("dispersion", "彩虹色边", 0, 150, 0.01, "%", "玻璃边缘出现红蓝彩虹光边的明显程度"),
                D("dispDepth", "色边范围", 0, 100, 0.01, "%", "彩虹光边往玻璃里面延伸多远"));

            AddSection("表面与光泽", false,
                D("edgeAngle", "边缘弧度", 50, 300, 0.01, "%", "玻璃边缘弯下去有多陡，越小越像厚切面，越大越平缓"),
                D("tint", "着色浓度", 0, 100, 0.01, "%", "玻璃染上颜色的深浅，0 表示无色透明"),
                D("spec", "边缘亮光", 0, 200, 0.01, "%", "玻璃四周反光亮边的明亮程度"),
                D("glowWidth", "亮边细度", 10, 60, 0.1, "", "边缘亮边有多细，数值越大亮边越纤细锐利"),
                D("grain", "磨砂颗粒", 0, 100, 0.01, "%", "玻璃表面磨砂颗粒的明显程度，0 表示完全光滑"),
                D("grainAngle", "纹理方向", -180, 180, 1, "°", "玻璃表面纹理或波纹的倾斜方向"),
                D("grainScale", "纹理粗细", 50, 600, 0.01, "%", "玻璃表面磨砂颗粒或波纹的粗细大小"));

            var secLight = AddSection("光影与颜色", false,
                D("lightDeg", "打光方向", -180, 180, 1, "°", "光线从哪个方向照过来，决定亮边主要在哪一侧"),
                D("shadow", "影子深浅", 0, 100, 0.01, "%", "玻璃落在页面上的影子有多深"));
            secLight.AddRow(_tintBar);

            SyncFrom(LoadSeed());
        }

        private CollapsibleSection AddSection(string title, bool collapsed, params Def[] defs)
        {
            var sec = new CollapsibleSection(title, collapsed);
            var th = OfficeTheme.Current;
            int sliderH = Math.Max(S(48), _fBase.Height + S(32));
            foreach (var d in defs)
            {
                var bar = new GlassSlider
                {
                    Caption = d.Label,
                    Unit = d.Unit,
                    Min = d.Min,
                    Max = d.Max,
                    Height = sliderH,
                    Margin = new Padding(0, S(2), 0, S(6)),
                    BackColor = th.PaneBg
                };
                if (!string.IsNullOrEmpty(d.Tip)) _tip.SetToolTip(bar, d.Tip);
                bar.ValueChanged += (s, e) => { if (!_suspend) { MarkCustom(); Restart(); } };
                _bars[d.Key] = bar;
                _defs[d.Key] = d;
                sec.AddRow(bar);
            }
            int row = _stack.RowCount++;
            _stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            sec.Dock = DockStyle.Fill;
            _stack.Controls.Add(sec, 0, row);
            return sec;
        }

        private void Restart()
        {
            _dirty = true;
            if (!_debounce.Enabled) _debounce.Start();
        }

        private void Fire()
        {
            if (Connect.LiveBusy) return;
            if (!_dirty) { _debounce.Stop(); return; }
            _dirty = false;
            string msg = Connect.LiveApply(CurrentParams());
            SetStatus(msg, msg == "渲染中…");
            UpdateVideoButtonVisibility();
        }

        private void ApplyMaterial()
        {
            string name = Convert.ToString(_mat.SelectedItem);
            if (string.Equals(name, CustomName, StringComparison.Ordinal))
            {
                _custom = true;
                _mat.Invalidate();
                return;
            }
            _curMaterial = name;
            _custom = false;
            SyncFrom(Materials.Get(name));
            Restart();
        }

        private void MarkCustom()
        {
            if (_custom) return;
            _custom = true;
            _suspend = true;
            try { _mat.SelectedIndex = _mat.Items.Count - 1; } catch { }
            finally { _suspend = false; }
            _mat.Invalidate();
        }

        private GlassParams LoadSeed()
        {
            try
            {
                int id;
                var p = Connect.LoadPaneParams(out id);
                if (p != null) { _loadedId = id; return p; }
            }
            catch { }
            return Materials.Get(_curMaterial);
        }

        internal void UpdateVideoButtonVisibility()
        {
#if !STATIC_ONLY
            try
            {
                bool hasVid = Connect.HasSelectedAnimVideo();
                if (_btnReAnim != null && !_btnReAnim.IsDisposed && _btnReAnim.Visible != hasVid)
                    _btnReAnim.Visible = hasVid;
            }
            catch { }
#endif
        }

        public void Reload(bool force = false)
        {
            if (IsDisposed) return;
            if (!force && Connect.Busy) return;
            var p = LoadSeed();
            SyncFrom(p);
            UpdateVideoButtonVisibility();
            SetStatus("就绪", false);
        }

        public void StopAll()
        {
            try { _pump.Stop(); } catch { }
            try { _sync.Stop(); } catch { }
            try { _debounce.Stop(); } catch { }
        }

        private void SyncSelection()
        {
            if (_suspend || Connect.Busy || !Visible) return;
            if (!Connect.IsPaneCurrentlyVisible()) return;
            foreach (var b in _bars.Values) if (b.Dragging) return;
            try
            {
                UpdateVideoButtonVisibility();
                int id;
                var p = Connect.LoadPaneParams(out id);
                if (p == null || id == 0 || id == _loadedId) return;
                _loadedId = id;
                SyncFrom(p);
                SetStatus("已同步所选玻璃", false);
            }
            catch { }
        }

        private int ToUiValue(Def d, double actual)
        {
            if (d.ToUi != null) return d.ToUi(actual);
            return (int)Math.Round(actual / d.Scale);
        }

        private double FromUiValue(Def d, int uiVal)
        {
            if (d.FromUi != null) return d.FromUi(uiVal);
            return uiVal * d.Scale;
        }

        private void SyncFrom(GlassParams p)
        {
            if (p == null) return;
            _seed = p.Clone();
            _suspend = true;
            try
            {
                var baseDef = Materials.Get(Materials.All.ContainsKey(p.Material ?? "") ? p.Material : _curMaterial);
                foreach (var kv in _bars)
                {
                    var d = _defs[kv.Key];
                    kv.Value.DefaultValue = ToUiValue(d, Get(baseDef, kv.Key));
                    kv.Value.Value = ToUiValue(d, Get(p, kv.Key));
                }
                if (_tintBar != null && p.tintColor != null)
                    _tintBar.Rgb = p.tintColor;

                bool isCustom = string.IsNullOrEmpty(p.Material)
                    || string.Equals(p.Material, CustomName, StringComparison.Ordinal)
                    || !Materials.All.ContainsKey(p.Material);
                if (isCustom)
                {
                    _custom = true;
                    _mat.SelectedIndex = _mat.Items.Count - 1;
                }
                else
                {
                    _custom = false;
                    _curMaterial = p.Material;
                    int i = _mat.Items.IndexOf(p.Material);
                    if (i >= 0) _mat.SelectedIndex = i;
                }
                _mat.Invalidate();
            }
            finally { _suspend = false; }
        }

        private static double Get(GlassParams p, string k)
        {
            switch (k)
            {
                case "bezel": return p.bezel;
                case "refract": return p.refract;
                case "thickness": return p.thickness;
                case "mag": return p.mag;
                case "blur": return p.blur;
                case "dispersion": return p.dispersion;
                case "dispDepth": return p.dispDepth;
                case "edgeAngle": return p.edgeAngle;
                case "tint": return p.tint;
                case "spec": return p.spec;
                case "glowWidth": return p.glowWidth;
                case "grain": return p.grain;
                case "grainAngle": return p.grainAngle;
                case "grainScale": return p.grainScale;
                case "lightDeg": return p.lightDeg;
                case "shadow": return p.shadow;
            }
            return 0;
        }

        private GlassParams CurrentParams()
        {
            var r = _seed.Clone();
            Func<string, double> V = k => FromUiValue(_defs[k], _bars[k].Value);
            r.bezel = V("bezel");
            r.refract = V("refract");
            r.thickness = V("thickness");
            r.mag = V("mag");
            r.blur = V("blur");
            r.dispersion = V("dispersion");
            r.dispDepth = V("dispDepth");
            r.edgeAngle = V("edgeAngle");
            r.tint = V("tint");
            r.spec = V("spec");
            r.glowWidth = V("glowWidth");
            r.grain = V("grain");
            r.grainAngle = V("grainAngle");
            r.grainScale = V("grainScale");
            r.lightDeg = V("lightDeg");
            r.shadow = V("shadow");
            if (_tintBar != null) r.tintColor = _tintBar.Rgb;
            r.Material = _custom ? CustomName : _curMaterial;
            return r;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                Connect.LiveApplied -= OnLiveApplied;
                try { _debounce.Stop(); _debounce.Dispose(); } catch { }
                try { _pump.Stop(); _pump.Dispose(); } catch { }
                try { _sync.Stop(); _sync.Dispose(); } catch { }
                try { _tip.Dispose(); } catch { }
                try { _fBase.Dispose(); } catch { }
                try { _fBold.Dispose(); } catch { }
                try { _fSmall.Dispose(); } catch { }
                try { _fMark.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// 供 PowerPoint 原生 CustomTaskPane (ICTPFactory.CreateCTP) 实例化的 ActiveX 宿主。
    /// 直接继承 UserControl（不继承 [ComVisible(false)] 类），完整暴露 OLE/ActiveX 接口，
    /// 让任务窗格像「动画窗格」「选择窗格」一样原生从右侧伸出。
    /// </summary>
    [ComVisible(true)]
    [Guid("6E4A9D12-5B8C-4F1E-A273-8C4D1E9B3F21")]
    [ProgId("LiquidGlassAddin.ParamPaneHost")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class ParamPaneHost : UserControl
    {
        private readonly ParamPane _inner;

        [ComVisible(false)]
        internal ParamPane Inner { get { return _inner; } }

        public ParamPaneHost()
        {
            AutoScaleMode = AutoScaleMode.None;
            BackColor = OfficeTheme.Current.PaneBg;
            _inner = new ParamPane { Dock = DockStyle.Fill };
            Controls.Add(_inner);
        }
    }

    /// <summary>独立面板容器（用于无 CTPFactory 的预览/降级环境），修复 FloatAt 改 TopLevel 异常。</summary>
    [ComVisible(false)]
    public class PaneForm : Form
    {
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr h);
        [DllImport("user32.dll")] private static extern IntPtr SetParent(IntPtr c, IntPtr p);
        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string cls, string title);
        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int L, T, R, B; }

        private const uint SWP_NOSIZE = 0x0001, SWP_NOMOVE = 0x0002, SWP_NOZORDER = 0x0004,
                           SWP_NOACTIVATE = 0x0010, SWP_SHOWWINDOW = 0x0040;

        private readonly System.Windows.Forms.Timer _fit;
        private readonly ParamPane _host;
        private readonly Font _fForm, _fTitle, _fClose;
        private IntPtr _bar;
        private int _w, _h;

        public ParamPane Host { get { return _host; } }
        public bool PaneVisible { get { try { return Visible; } catch { return false; } } }
        public bool Alive { get { try { return IsWindow(Handle); } catch { return false; } } }

        internal static IntPtr PptHwnd()
        {
            IntPtr h = Process.GetCurrentProcess().MainWindowHandle;
            if (UsableWindow(h)) return h;
            foreach (var cls in new[] { "Framework::CFrame", "PPTFrameClass" })
            {
                try { h = FindWindow(cls, null); if (UsableWindow(h)) return h; } catch { }
            }
            try
            {
                foreach (var p in Process.GetProcessesByName("POWERPNT"))
                    if (UsableWindow(p.MainWindowHandle)) return p.MainWindowHandle;
            }
            catch { }
            return IntPtr.Zero;
        }

        private static bool UsableWindow(IntPtr h)
        {
            if (h == IntPtr.Zero) return false;
            try
            {
                if (!IsWindow(h) || IsIconic(h)) return false;
                RECT r;
                if (!GetWindowRect(h, out r)) return false;
                return (r.R - r.L) > 300 && (r.B - r.T) > 200;
            }
            catch { return false; }
        }

        internal static IWin32Window PptOwner()
        {
            IntPtr h = PptHwnd();
            return h == IntPtr.Zero ? null : new WinWrap(h);
        }

        private class WinWrap : IWin32Window
        {
            private readonly IntPtr _h;
            public WinWrap(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }

        public PaneForm()
        {
            var th = OfficeTheme.Current;
            _fForm = new Font("Microsoft YaHei UI", 9f);
            _fTitle = new Font("Microsoft YaHei UI", 10.5f, FontStyle.Bold);
            _fClose = new Font("Segoe UI", 9.5f);

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = th.PaneBg;
            AutoScaleMode = AutoScaleMode.None;
            Font = _fForm;
            KeyPreview = true;
            DoubleBuffered = true;
            Width = S(330);
            Height = S(780);

            var head = new Panel { Dock = DockStyle.Top, Height = S(42), BackColor = th.PaneBg };
            head.Paint += (s, e) =>
            {
                using (var p = new Pen(th.Divider, 1f))
                    e.Graphics.DrawLine(p, 0, head.Height - 1, head.Width, head.Height - 1);
            };

            var close = new Label
            {
                Text = "✕",
                Dock = DockStyle.Right,
                Width = S(38),
                ForeColor = th.TextSec,
                Font = _fClose,
                TextAlign = ContentAlignment.MiddleCenter,
                Cursor = Cursors.Hand,
                BackColor = Color.Transparent
            };
            close.MouseEnter += (s, e) => { close.BackColor = th.HeaderHover; close.ForeColor = th.TextPri; };
            close.MouseLeave += (s, e) => { close.BackColor = Color.Transparent; close.ForeColor = th.TextSec; };
            close.Click += (s, e) => Connect.HidePane();

            var title = new Label
            {
                Text = "设置液态玻璃",
                Dock = DockStyle.Fill,
                Font = _fTitle,
                ForeColor = th.TextPri,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(S(14), 0, 0, 0),
                BackColor = Color.Transparent
            };

            head.Controls.Add(title);
            head.Controls.Add(close);

            _host = new ParamPane { Dock = DockStyle.Fill };
            Controls.Add(_host);
            Controls.Add(head);

            _fit = new System.Windows.Forms.Timer { Interval = 250 };
            _fit.Tick += OnFit;
        }

        private int S(double v)
        {
            float sc = 1f;
            try { sc = DeviceDpi / 96f; } catch { }
            if (sc < 0.5f) sc = 1f;
            return (int)Math.Round(v * sc);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (var p = new Pen(OfficeTheme.Current.Divider, 1f))
                e.Graphics.DrawLine(p, 0, 0, 0, Height);
        }

        internal bool Attach(IntPtr bar)
        {
            if (bar == IntPtr.Zero || !IsWindow(bar)) return false;
            _bar = bar;
            _w = _h = 0;
            if (!IsHandleCreated) CreateHandle();
            if (TopLevel) { Parent = null; TopLevel = false; }
            SetParent(Handle, bar);
            Visible = true;
            Fit();
            EnsureTop();
            _fit.Start();
            return GetParent(Handle) == bar;
        }

        internal void FloatAt()
        {
            _fit.Stop();
            _bar = IntPtr.Zero;
            IntPtr ppt = PptHwnd();
            // 必须先脱离 WinForms Parent（_paneHolder），才能把 TopLevel 设为 true，否则抛 ArgumentException
            if (Parent != null) Parent = null;
            if (IsHandleCreated) SetParent(Handle, IntPtr.Zero);
            if (!TopLevel) TopLevel = true;
            RECT wr;
            if (ppt != IntPtr.Zero && GetWindowRect(ppt, out wr))
            {
                int rh = Math.Max(Connect.RibbonHeight(), S(140));
                int sh = Math.Max(Connect.StatusBarHeight(), S(24));
                int w = S(330), h = Math.Max(S(380), (wr.B - wr.T) - rh - sh - 12);
                SetBounds(wr.R - w - 10, wr.T + rh + 4, w, h);
            }
            TopMost = false;
            var owner = PptOwner();
            if (!Visible) { if (owner != null) Show(owner); else Show(); }
            BringToFront();
        }

        internal void Detach(IntPtr holder)
        {
            _fit.Stop();
            _bar = IntPtr.Zero;
            try
            {
                Visible = false;
                if (!TopLevel && holder != IntPtr.Zero && IsWindow(holder)) SetParent(Handle, holder);
            }
            catch { }
        }

        public void Reload()
        {
            try { _host.Reload(); } catch { }
        }

        public void Shutdown()
        {
            try { _fit.Stop(); _fit.Dispose(); } catch { }
            try { _host.StopAll(); } catch { }
        }

        private void Fit()
        {
            if (_bar == IntPtr.Zero || !IsWindow(_bar)) return;
            RECT r;
            if (!GetClientRect(_bar, out r)) return;
            int w = Math.Max(1, r.R - r.L), h = Math.Max(1, r.B - r.T);
            if (w == _w && h == _h) return;
            _w = w; _h = h;
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, w, h, SWP_NOACTIVATE | SWP_SHOWWINDOW);
        }

        private void OnFit(object sender, EventArgs e)
        {
            try
            {
                if (!IsWindow(Handle)) { _fit.Stop(); Connect.PaneLost(this); return; }
                if (_bar == IntPtr.Zero || !IsWindow(_bar) || !IsWindowVisible(_bar))
                {
                    IntPtr nb = Connect.FindDockBar();
                    if (nb != IntPtr.Zero) { Attach(nb); return; }
                    _fit.Stop();
                    Connect.HidePane();
                    return;
                }
                if (GetParent(Handle) != _bar) SetParent(Handle, _bar);
                Fit();
            }
            catch { }
        }

        private void EnsureTop()
        {
            try { SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW); }
            catch { }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                Shutdown();
                try { _fForm.Dispose(); } catch { }
                try { _fTitle.Dispose(); } catch { }
                try { _fClose.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
