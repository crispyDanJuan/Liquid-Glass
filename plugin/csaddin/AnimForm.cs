using System;
using System.Drawing;
using System.Windows.Forms;

namespace LiquidGlassAddin
{
    /// <summary>
    /// 录制动画设置对话框（双模式）：
    /// 1) 读取 PPT 动画（高级）：支持按 PowerPoint「动画窗格」全局顺序一起录制多块玻璃（含多段点击接力、进入/强调/退出/路径），也支持只录单块；
    /// 2) 快速设置（初级）：支持直线平移、4 种常用曲线（上弧线/下弧线/S 曲线/绕圈）与原地旋转。
    /// </summary>
    public class AnimForm : Form
    {
        private readonly Panel _tabBar;
        private readonly Button _tabPpt, _tabQuick;
        private readonly Panel _pagePpt, _pageQuick;

        // PPT 动画模式控件
        private readonly Panel _scopeRow;
        private readonly RadioButton _rbAll, _rbSingle;
        private readonly TextBox _pptList;
        private readonly Label _pptMeta;
        private readonly ComboBox _pptFps;

        // 快速设置模式控件
        private readonly ComboBox _move, _ease, _quickFps;
        private readonly NumericUpDown _dist, _rot, _dur, _strength;
        private readonly Label _speed, _distHint;

        // 公共底部控件
        private readonly CheckBox _keep;
        private readonly Button _ok, _cancel;
        private readonly Font _font, _fontBold;

        private readonly SlideChoreography _singleChoreo;
        private readonly SlideChoreography _allChoreo;
        private bool _pptMode;

        internal AnimSpec Spec;

        internal static AnimSpec Ask(AnimSpec initial = null, SlideChoreography singleChoreo = null, SlideChoreography allChoreo = null)
        {
            using (var f = new AnimForm(initial, singleChoreo, allChoreo))
            {
                IntPtr owner = PaneForm.PptHwnd();
                DialogResult r = owner != IntPtr.Zero ? f.ShowDialog(new OwnerHandle(owner)) : f.ShowDialog();
                return r == DialogResult.OK ? f.Spec : null;
            }
        }

        private class OwnerHandle : IWin32Window
        {
            private readonly IntPtr _h;
            public OwnerHandle(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }

        public AnimForm() : this(null, null, null) { }

        internal AnimForm(AnimSpec initial, SlideChoreography singleChoreo, SlideChoreography allChoreo)
        {
            _singleChoreo = singleChoreo;
            _allChoreo = (allChoreo != null && allChoreo.Tracks.Count > 1 && allChoreo.HasAnimations) ? allChoreo : null;

            var th = OfficeTheme.Current;
            _font = new Font("Microsoft YaHei UI", 9f);
            _fontBold = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);

            Text = "录制液态玻璃动画";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            BackColor = th.PaneBg;
            ForeColor = th.TextPri;
            Font = _font;

            float sc = OfficeTheme.GetDpiScale();
            try { float d = DeviceDpi / 96f; if (d > sc) sc = d; } catch { }
            Func<int, int> S = v => (int)Math.Round(v * sc);

            bool hasAnyPpt = (_allChoreo != null && _allChoreo.HasAnimations)
                          || (_singleChoreo != null && _singleChoreo.HasAnimations);
            int badgeCnt = _allChoreo != null ? _allChoreo.TotalEffects : (_singleChoreo != null ? _singleChoreo.TotalEffects : 0);

            var root = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(S(20), S(16), S(20), S(18)),
                BackColor = th.PaneBg
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int r = 0; r < 4; r++) root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            /* ---- Row 0: 顶部双模式切换条 ---- */
            _tabBar = new Panel
            {
                Height = Math.Max(S(36), _font.Height + S(16)),
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, S(12)),
                BackColor = th.PaneBg
            };
            _tabBar.Paint += (s, e) =>
            {
                using (var p = new Pen(th.Divider, 1f))
                    e.Graphics.DrawLine(p, 0, _tabBar.Height - 1, _tabBar.Width, _tabBar.Height - 1);
            };

            string pptTabTitle = hasAnyPpt
                ? ("读取 PPT 动画（已检测到 " + badgeCnt + " 个）")
                : "读取 PPT 动画";
            _tabPpt = MakeTabButton(pptTabTitle, th, S);
            _tabQuick = MakeTabButton("快速设置（直线 / 曲线）", th, S);
            _tabPpt.Location = new Point(0, 0);
            _tabQuick.Location = new Point(_tabPpt.Width + S(8), 0);
            _tabPpt.Click += delegate { SwitchMode(true); };
            _tabQuick.Click += delegate { SwitchMode(false); };
            _tabBar.Controls.Add(_tabPpt);
            _tabBar.Controls.Add(_tabQuick);
            _tabBar.MinimumSize = new Size(_tabPpt.Width + _tabQuick.Width + S(16), _tabBar.Height);
            root.Controls.Add(_tabBar, 0, 0);

            /* ---- Row 1: 内容切换区 ---- */
            var contentHost = new Panel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                BackColor = th.PaneBg,
                Margin = new Padding(0)
            };

            // === 页面 A：读取 PPT 原生动画 ===
            var gpPpt = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 4,
                BackColor = th.PaneBg,
                Margin = new Padding(0)
            };
            gpPpt.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            gpPpt.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int r = 0; r < 4; r++) gpPpt.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // 多块玻璃范围切换行（仅当本页有多块带动画的玻璃时显示）
            _scopeRow = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                BackColor = th.PaneBg,
                Margin = new Padding(0, 0, 0, S(8)),
                Visible = (_allChoreo != null)
            };
            _rbAll = new RadioButton
            {
                AutoSize = true,
                Text = _allChoreo != null
                    ? ("按动画窗格顺序一起录本页全部 " + _allChoreo.Tracks.Count + " 块玻璃（推荐）")
                    : "按顺序一起录全部玻璃",
                Checked = (_allChoreo != null),
                ForeColor = th.TextPri,
                Margin = new Padding(0, 0, S(14), 0)
            };
            _rbSingle = new RadioButton
            {
                AutoSize = true,
                Text = "只录当前选中的这块",
                Checked = (_allChoreo == null),
                ForeColor = th.TextPri,
                Margin = new Padding(0)
            };
            _rbAll.CheckedChanged += delegate { RefreshPptSummary(); };
            _rbSingle.CheckedChanged += delegate { RefreshPptSummary(); };
            _scopeRow.Controls.Add(_rbAll);
            _scopeRow.Controls.Add(_rbSingle);
            gpPpt.Controls.Add(_scopeRow, 0, 0);
            gpPpt.SetColumnSpan(_scopeRow, 2);

            _pptMeta = new Label
            {
                AutoSize = true,
                ForeColor = th.TextPri,
                Font = _fontBold,
                Margin = new Padding(0, 0, 0, S(8))
            };
            gpPpt.Controls.Add(_pptMeta, 0, 1);
            gpPpt.SetColumnSpan(_pptMeta, 2);

            _pptList = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                TabStop = false,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = th.InputBg,
                ForeColor = th.TextPri,
                Width = S(460),
                Height = S(132),
                Margin = new Padding(0, 0, 0, S(10))
            };
            gpPpt.Controls.Add(_pptList, 0, 2);
            gpPpt.SetColumnSpan(_pptList, 2);

            gpPpt.Controls.Add(MakeLabel("画面流畅度", th, S), 0, 3);
            _pptFps = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = S(220),
                BackColor = th.InputBg,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(4), 0, S(6))
            };
            _pptFps.Items.AddRange(new object[] { "30 帧/秒（推荐，生成更快）", "60 帧/秒（更丝滑，耗时翻倍）" });
            _pptFps.SelectedIndex = 0;
            gpPpt.Controls.Add(_pptFps, 1, 3);
            _pagePpt = gpPpt;

            // === 页面 B：快速设置（初级直线 + 曲线 + 旋转） ===
            var grid = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 6,
                BackColor = th.PaneBg,
                Margin = new Padding(0)
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(146)));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int r = 0; r < 6; r++) grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            grid.Controls.Add(MakeLabel("怎么移动", th, S), 0, 0);
            _move = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill,
                BackColor = th.InputBg,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(4), 0, S(6))
            };
            _move.Items.AddRange(new object[]
            {
                "向右直线移动", "向左直线移动", "向下直线移动", "向上直线移动",
                "向右上方弧线", "向右下方弧线", "向右 S 形曲线", "原地画圆绕圈",
                "原地旋转"
            });
            _move.SelectedIndex = 0;
            _move.SelectedIndexChanged += delegate { UpdateQuickState(); };
            grid.Controls.Add(_move, 1, 0);
            grid.SetColumnSpan(_move, 2);

            grid.Controls.Add(MakeLabel("移动幅度 (%)", th, S), 0, 1);
            _dist = Num(0, 100, 1, 55, 0, th, S);
            _dist.ValueChanged += delegate { UpdateSpeed(); };
            grid.Controls.Add(_dist, 1, 1);
            _distHint = MakeHint("按页面宽 / 高的百分比算", th, S);
            grid.Controls.Add(_distHint, 2, 1);

            grid.Controls.Add(MakeLabel("旋转角度 (°)", th, S), 0, 2);
            _rot = Num(-360, 360, 1, 0, 0, th, S);
            _rot.ValueChanged += delegate { UpdateSpeed(); };
            grid.Controls.Add(_rot, 1, 2);
            grid.Controls.Add(MakeHint("在当前基础上多转多少度", th, S), 2, 2);

            grid.Controls.Add(MakeLabel("动画时长 (秒)", th, S), 0, 3);
            _dur = Num(0.3m, 30m, 0.1m, 3m, 1, th, S);
            _dur.ValueChanged += delegate { UpdateSpeed(); };
            grid.Controls.Add(_dur, 1, 3);
            _speed = MakeHint("", th, S);
            grid.Controls.Add(_speed, 2, 3);

            grid.Controls.Add(MakeLabel("变速效果", th, S), 0, 4);
            _ease = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill,
                BackColor = th.InputBg,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(4), S(6), S(6))
            };
            _ease.Items.AddRange(new object[] { "匀速", "先慢后快", "先快后慢", "两头慢中间快" });
            _ease.SelectedIndex = 3;
            _ease.SelectedIndexChanged += delegate { UpdateQuickState(); };
            grid.Controls.Add(_ease, 1, 4);

            var strPanel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(S(8), S(2), 0, S(4)),
                BackColor = th.PaneBg
            };
            var lStr = new Label
            {
                Text = "明显程度",
                AutoSize = true,
                ForeColor = th.TextSec,
                Margin = new Padding(0, S(5), S(8), 0)
            };
            _strength = Num(0, 100, 10, 100, 0, th, S);
            _strength.Dock = DockStyle.None;
            _strength.Width = S(76);
            _strength.Margin = new Padding(0, S(2), 0, 0);
            strPanel.Controls.Add(lStr);
            strPanel.Controls.Add(_strength);
            grid.Controls.Add(strPanel, 2, 4);

            grid.Controls.Add(MakeLabel("画面流畅度", th, S), 0, 5);
            _quickFps = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill,
                BackColor = th.InputBg,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(4), 0, S(6))
            };
            _quickFps.Items.AddRange(new object[] { "30 帧/秒（推荐）", "60 帧/秒（超丝滑）" });
            _quickFps.SelectedIndex = 0;
            grid.Controls.Add(_quickFps, 1, 5);
            grid.Controls.Add(MakeHint("60 帧更流畅，生成时间会翻倍", th, S), 2, 5);

            _pageQuick = grid;

            contentHost.Controls.Add(_pagePpt);
            contentHost.Controls.Add(_pageQuick);
            root.Controls.Add(contentHost, 0, 1);

            /* ---- Row 2: 公共保留原玻璃选项 ---- */
            _keep = new CheckBox
            {
                Text = "保留原玻璃（录完先藏起来，删掉视频会自动恢复）",
                Checked = true,
                AutoSize = true,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(10), 0, S(14))
            };
            root.Controls.Add(_keep, 0, 2);

            /* ---- Row 3: 底部确认/取消按钮 ---- */
            var btnBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = new Padding(0, S(2), 0, 0),
                BackColor = th.PaneBg
            };

            int btnH = Math.Max(S(32), _font.Height + S(14));
            _cancel = new Button
            {
                Text = "取消",
                DialogResult = DialogResult.Cancel,
                Width = Math.Max(S(82), TextRenderer.MeasureText("取消", _font).Width + S(32)),
                Height = btnH,
                FlatStyle = FlatStyle.Flat,
                BackColor = th.BtnBg,
                ForeColor = th.TextPri,
                Margin = new Padding(S(10), 0, 0, 0)
            };
            _cancel.FlatAppearance.BorderColor = th.BtnBorder;

            _ok = new Button
            {
                Text = "开始录制",
                Width = Math.Max(S(108), TextRenderer.MeasureText("开始录制", _font).Width + S(34)),
                Height = btnH,
                FlatStyle = FlatStyle.Flat,
                BackColor = th.Accent,
                ForeColor = Color.White,
                Margin = new Padding(0)
            };
            _ok.FlatAppearance.BorderSize = 0;
            _ok.Click += OnStartClick;

            btnBar.Controls.Add(_cancel);
            btnBar.Controls.Add(_ok);
            root.Controls.Add(btnBar, 0, 3);

            Controls.Add(root);
            AcceptButton = _ok;
            CancelButton = _cancel;

            if (initial != null)
            {
                string[] moves = { "right", "left", "down", "up", "arc_up", "arc_down", "s_curve", "circle", "spin" };
                int mi = Array.IndexOf(moves, initial.Move ?? "right");
                if (mi >= 0) _move.SelectedIndex = mi;
                _dist.Value = Math.Max(_dist.Minimum, Math.Min(_dist.Maximum, (decimal)initial.DistPct));
                _rot.Value = Math.Max(_rot.Minimum, Math.Min(_rot.Maximum, (decimal)initial.RotDeg));
                _dur.Value = Math.Max(_dur.Minimum, Math.Min(_dur.Maximum, (decimal)initial.Dur));
                int ei = Array.IndexOf(new[] { "linear", "in", "out", "inout" }, initial.Ease ?? "inout");
                if (ei >= 0) _ease.SelectedIndex = ei;
                _strength.Value = Math.Max(_strength.Minimum, Math.Min(_strength.Maximum, (decimal)Math.Round(initial.EaseStrength * 100.0)));
                _keep.Checked = initial.KeepOriginal;
                int fi = initial.Fps >= 50 ? 1 : 0;
                _pptFps.SelectedIndex = fi;
                _quickFps.SelectedIndex = fi;
            }

            UpdateQuickState();
            RefreshPptSummary();
            SwitchMode(hasAnyPpt);
        }

        private SlideChoreography ActiveChoreo
        {
            get
            {
                if (_allChoreo != null && _rbAll != null && _rbAll.Checked) return _allChoreo;
                return _singleChoreo;
            }
        }

        private void RefreshPptSummary()
        {
            var th = OfficeTheme.Current;
            var ch = ActiveChoreo;
            bool ok = ch != null && ch.HasAnimations;
            if (ok)
            {
                string segInfo = ch.Segments.Count > 1 ? ("，分 " + ch.Segments.Count + " 次点击接力播放") : "";
                string glassInfo = ch.Tracks.Count > 1 ? ("涉及 " + ch.Tracks.Count + " 块玻璃") : "";
                string bgInfo = ch.BgTracks.Count > 0
                    ? ((string.IsNullOrEmpty(glassInfo) ? "含 " : " + ") + ch.BgTracks.Count + " 个动态底图元素")
                    : "";
                string headInfo = (glassInfo + bgInfo);
                if (!string.IsNullOrEmpty(headInfo)) headInfo += "，";
                int totalAll = ch.TotalEffects + ch.TotalBgEffects;
                _pptMeta.ForeColor = th.TextPri;
                _pptMeta.Font = _fontBold;
                _pptMeta.Text = string.Format("{0}共 {1} 个动画（总计约 {2:0.##} 秒{3}）：", headInfo, totalAll, ch.TotalDuration, segInfo);
                _pptList.ForeColor = th.TextPri;
                _pptList.Text = ch.BuildSummary();
            }
            else
            {
                _pptMeta.ForeColor = th.TextSec;
                _pptMeta.Font = _font;
                _pptMeta.Text = "这块玻璃还没有添加 PowerPoint 动画";
                _pptList.ForeColor = th.TextSec;
                _pptList.Text = "怎么用：\r\n"
                    + "1. 先在 PowerPoint 顶部「动画」选项卡里，给玻璃添加进入、强调、退出或动作路径（支持多块玻璃一起编排顺序）。\r\n"
                    + "2. 再回来点「录制动画」，插件就会严格按动画窗格的顺序自动逐帧生成液态玻璃视频。\r\n\r\n"
                    + "如果只想简单让玻璃沿直线或弧线移动，可以直接点上面「快速设置」。";
            }
            if (_pptMode && _ok != null)
            {
                _ok.Enabled = ok;
                _ok.BackColor = ok ? th.Accent : th.TrackBg;
            }
        }

        private Button MakeTabButton(string text, OfficeTheme th, Func<int, int> S)
        {
            int w = Math.Max(S(120), TextRenderer.MeasureText(text, _fontBold).Width + S(26));
            int h = Math.Max(S(32), _font.Height + S(12));
            var btn = new Button
            {
                Text = text,
                Width = w,
                Height = h,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                BackColor = th.PaneBg,
                ForeColor = th.TextSec,
                Font = _font,
                TabStop = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = th.HeaderHover;
            btn.Paint += (s, e) =>
            {
                bool active = (ReferenceEquals(btn, _tabPpt) && _pptMode) || (ReferenceEquals(btn, _tabQuick) && !_pptMode);
                if (active)
                {
                    using (var p = new Pen(th.Accent, Math.Max(2f, S(3))))
                        e.Graphics.DrawLine(p, S(6), btn.Height - 2, btn.Width - S(6), btn.Height - 2);
                }
            };
            return btn;
        }

        private void SwitchMode(bool pptMode)
        {
            var th = OfficeTheme.Current;
            _pptMode = pptMode;
            _pagePpt.Visible = pptMode;
            _pageQuick.Visible = !pptMode;

            _tabPpt.Font = pptMode ? _fontBold : _font;
            _tabPpt.ForeColor = pptMode ? th.Accent : th.TextSec;
            _tabQuick.Font = !pptMode ? _fontBold : _font;
            _tabQuick.ForeColor = !pptMode ? th.Accent : th.TextSec;
            _tabPpt.Invalidate();
            _tabQuick.Invalidate();

            var ch = ActiveChoreo;
            bool hasPpt = (ch != null && ch.HasAnimations);
            _ok.Enabled = !pptMode || hasPpt;
            _ok.BackColor = _ok.Enabled ? th.Accent : th.TrackBg;
            PerformLayout();
        }

        private void OnStartClick(object sender, EventArgs e)
        {
            if (_pptMode)
            {
                var ch = ActiveChoreo;
                if (ch == null || !ch.HasAnimations) return;
                Spec = new AnimSpec
                {
                    Mode = "ppt",
                    ScopeAll = (_allChoreo != null && _rbAll.Checked),
                    Fps = _pptFps.SelectedIndex == 1 ? 60 : 30,
                    Dur = Math.Max(0.1, ch.TotalDuration),
                    KeepOriginal = _keep.Checked,
                    Choreography = ch
                };
            }
            else
            {
                string[] moves = { "right", "left", "down", "up", "arc_up", "arc_down", "s_curve", "circle", "spin" };
                int mi = Math.Max(0, Math.Min(moves.Length - 1, _move.SelectedIndex));
                Spec = new AnimSpec
                {
                    Mode = "quick",
                    ScopeAll = false,
                    Move = moves[mi],
                    DistPct = mi == 8 ? 0 : (double)_dist.Value,
                    RotDeg = (double)_rot.Value,
                    Dur = (double)_dur.Value,
                    Fps = _quickFps.SelectedIndex == 1 ? 60 : 30,
                    Ease = new[] { "linear", "in", "out", "inout" }[_ease.SelectedIndex],
                    EaseStrength = _ease.SelectedIndex == 0 ? 0 : (double)_strength.Value / 100.0,
                    KeepOriginal = _keep.Checked
                };
            }
            DialogResult = DialogResult.OK;
            Close();
        }

        private void UpdateQuickState()
        {
            bool spin = _move.SelectedIndex == 8;
            bool circle = _move.SelectedIndex == 7;
            _dist.Enabled = !spin;
            if (spin) _distHint.Text = "原地旋转不需要移动幅度";
            else if (circle) _distHint.Text = "圆圈直径占页面短边的百分比";
            else _distHint.Text = "按页面宽 / 高的百分比算";
            if (spin && _rot.Value == 0) _rot.Value = 360;
            if (circle && _dist.Value > 40) _dist.Value = 25;
            _strength.Enabled = _ease.SelectedIndex != 0;
            UpdateSpeed();
        }

        private void UpdateSpeed()
        {
            if (_speed == null || _dist == null || _dur == null) return;
            if (_move != null && _move.SelectedIndex == 8)
            {
                double degPerSec = Math.Abs((double)_rot.Value) / Math.Max(0.1, (double)_dur.Value);
                _speed.Text = "每秒约转 " + degPerSec.ToString("0.0") + " °";
                return;
            }
            double v = (double)_dist.Value / Math.Max(0.1, (double)_dur.Value);
            _speed.Text = "每秒约移 " + v.ToString("0.0") + " % 页面";
        }

        private static Label MakeLabel(string text, OfficeTheme th, Func<int, int> S)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(6), S(12), S(6))
            };
        }

        private static Label MakeHint(string text, OfficeTheme th, Func<int, int> S)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = th.TextSec,
                Margin = new Padding(S(10), S(6), 0, S(6))
            };
        }

        private static NumericUpDown Num(decimal min, decimal max, decimal step, decimal val, int decimals, OfficeTheme th, Func<int, int> S)
        {
            return new NumericUpDown
            {
                Minimum = min,
                Maximum = max,
                Increment = step,
                Value = val,
                DecimalPlaces = decimals,
                Dock = DockStyle.Fill,
                BackColor = th.InputBg,
                ForeColor = th.TextPri,
                Margin = new Padding(0, S(4), 0, S(6))
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_font != null) _font.Dispose();
                if (_fontBold != null) _fontBold.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>录制期间的模态进度窗口：支持实时帧进度显示与安全取消。</summary>
    internal class AnimProgress : Form
    {
        private readonly Label _label;
        private readonly ProgressBar _bar;
        private readonly Button _cancel;
        private readonly Font _font;
        private readonly int _total;

        internal AnimProgress(int frames, int w, int h, Action onCancel = null)
        {
            _total = Math.Max(1, frames);
            var th = OfficeTheme.Current;
            _font = new Font("Microsoft YaHei UI", 9f);

            Text = "正在录制动画";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ControlBox = false;
            AutoScaleMode = AutoScaleMode.Dpi;
            BackColor = th.PaneBg;
            ForeColor = th.TextPri;
            Font = _font;

            float sc = OfficeTheme.GetDpiScale();
            try { float d = DeviceDpi / 96f; if (d > sc) sc = d; } catch { }
            Func<int, int> S = v => (int)Math.Round(v * sc);

            ClientSize = new Size(S(390), S(136));

            _label = new Label
            {
                Text = "正在生成第 0 / " + _total + " 帧画面…",
                ForeColor = th.TextPri,
                AutoEllipsis = true,
                Location = new Point(S(18), S(18)),
                Size = new Size(S(354), Math.Max(S(24), _font.Height + S(6)))
            };
            Controls.Add(_label);

            _bar = new ProgressBar
            {
                Style = ProgressBarStyle.Continuous,
                Minimum = 0,
                Maximum = _total,
                Value = 0,
                Location = new Point(S(18), S(52)),
                Size = new Size(S(354), S(18))
            };
            Controls.Add(_bar);

            int cBtnW = Math.Max(S(82), TextRenderer.MeasureText("取消", _font).Width + S(28));
            int cBtnH = Math.Max(S(30), _font.Height + S(12));
            _cancel = new Button
            {
                Text = "取消",
                FlatStyle = FlatStyle.Flat,
                BackColor = th.BtnBg,
                ForeColor = th.TextPri,
                Location = new Point(S(372) - cBtnW, S(86)),
                Size = new Size(cBtnW, cBtnH)
            };
            _cancel.FlatAppearance.BorderColor = th.BtnBorder;
            _cancel.Click += delegate
            {
                _cancel.Enabled = false;
                _label.Text = "正在取消…";
                if (onCancel != null) onCancel();
            };
            Controls.Add(_cancel);
        }

        internal void UpdateProgress(int current, int total)
        {
            if (IsDisposed) return;
            int t = Math.Max(1, total);
            int c = Math.Max(0, Math.Min(t, current));
            if (_bar.Maximum != t) _bar.Maximum = t;
            _bar.Value = c;
            int pct = (int)Math.Round(100.0 * c / t);
            _label.Text = "正在生成视频：第 " + c + " / " + t + " 帧（" + pct + "%）";
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _font != null) _font.Dispose();
            base.Dispose(disposing);
        }
    }
}
