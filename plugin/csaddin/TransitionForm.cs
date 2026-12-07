using System;
using System.Drawing;
using System.Windows.Forms;

namespace LiquidGlassAddin
{
    /// <summary>
    /// 页面切换录制设置弹窗：
    /// 展示上一页 → 当前页的切换识别、底图引擎自动分流提示、玻璃配对清单，
    /// 并支持在「B 页开场临时视频（不加页数）」与「A/B 之间自动过渡页（编辑零遮挡）」间自由切换，
    /// 以及一键暂隐/恢复与还原原切换。
    /// </summary>
    internal sealed class TransitionForm : Form
    {
        private readonly NumericUpDown _dur;
        private readonly ComboBox _fps;
        private readonly ComboBox _res;
        private readonly RadioButton _rbInPlace;
        private readonly RadioButton _rbBridge;
        private readonly Font _font, _fontBold;

        internal TransitionSpec Spec;
        internal string ActionResult = "cancel"; // "ok" | "restore" | "toggle_vis" | "cancel"

        internal static TransitionSpec Ask(TransitionPreviewInfo preview, TransitionSpec initial, out string action)
        {
            using (var f = new TransitionForm(preview, initial))
            {
                IntPtr owner = PaneForm.PptHwnd();
                if (owner != IntPtr.Zero) f.ShowDialog(new OwnerHandle(owner));
                else f.ShowDialog();
                action = f.ActionResult;
                return f.ActionResult == "ok" ? f.Spec : null;
            }
        }

        private sealed class OwnerHandle : IWin32Window
        {
            private readonly IntPtr _h;
            public OwnerHandle(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }

        private TransitionForm(TransitionPreviewInfo preview, TransitionSpec initial)
        {
            var th = OfficeTheme.Current;
            _font = new Font("Microsoft YaHei UI", 9f);
            _fontBold = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);

            Text = "录制跨页液态玻璃切换";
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

            int contentW = S(470);

            var root = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 6,
                Padding = new Padding(S(20), S(16), S(20), S(18)),
                BackColor = th.PaneBg
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int r = 0; r < 6; r++) root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            /* ---- Row 0: 顶部切换摘要信息卡 ---- */
            var headerPanel = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                MinimumSize = new Size(contentW, 0),
                BackColor = th.CardBg,
                Padding = new Padding(S(12), S(10), S(12), S(10)),
                Margin = new Padding(0, 0, 0, S(12))
            };
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            headerPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            headerPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            string titleLine = string.Format("第 {0} 页  →  第 {1} 页    原切换：{2}",
                preview.SlideIndexA, preview.SlideIndexB, preview.EffectDisplayName);
            var lblHead = new Label
            {
                Text = titleLine,
                Font = _fontBold,
                ForeColor = th.TextPri,
                AutoSize = true,
                MaximumSize = new Size(contentW - S(24), 0),
                Margin = new Padding(0, 0, 0, S(4))
            };
            string bgHint = preview.LikelyDynamicBg
                ? "底图模式：检测到背景变化或原生切换，将自动借用 PPT 原生底图 + 实时折射合成"
                : "底图模式：两页底图一致，将走极速直出通道（约 1 秒出片）";
            if (preview.HasExistingTransition)
            {
                string st = preview.ExistingMode == "bridge"
                    ? "当前状态：已生成「自动过渡页」"
                    : (preview.ExistingHidden ? "当前状态：开场过渡视频已暂隐（放映前请先恢复显示）" : "当前状态：已生成「本页开场过渡视频」");
                bgHint += "\r\n" + st;
            }
            var lblSub = new Label
            {
                Text = bgHint,
                Font = _font,
                ForeColor = th.TextSec,
                AutoSize = true,
                MaximumSize = new Size(contentW - S(24), 0),
                Margin = new Padding(0)
            };
            headerPanel.Controls.Add(lblHead, 0, 0);
            headerPanel.Controls.Add(lblSub, 0, 1);
            root.Controls.Add(headerPanel, 0, 0);

            /* ---- Row 1: 玻璃配对清单 ---- */
            var pairPanel = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = th.PaneBg,
                Margin = new Padding(0, 0, 0, S(12))
            };
            pairPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            pairPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            pairPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            string pairTitle = string.Format("跨页玻璃配对（配对 {0} 组 · 淡出 {1} · 淡入 {2}，支持 !! 强制配对）",
                preview.MatchedCount, preview.FadeOutCount, preview.FadeInCount);
            pairPanel.Controls.Add(new Label
            {
                Text = pairTitle,
                Font = _fontBold,
                ForeColor = th.TextPri,
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(6))
            }, 0, 0);

            var txtList = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Width = contentW,
                Height = S(96),
                BackColor = th.CardBg,
                ForeColor = th.TextPri,
                BorderStyle = BorderStyle.FixedSingle,
                Font = _font,
                Text = preview.SummaryLines,
                TabStop = false,
                Margin = new Padding(0)
            };
            pairPanel.Controls.Add(txtList, 0, 1);
            root.Controls.Add(pairPanel, 0, 1);

            /* ---- Row 2: 参数设置网格 ---- */
            var grid = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 3,
                BackColor = th.PaneBg,
                Margin = new Padding(0, 0, 0, S(12))
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int r = 0; r < 3; r++) grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _dur = new NumericUpDown
            {
                DecimalPlaces = 2,
                Increment = 0.1m,
                Minimum = 0.25m,
                Maximum = 10.0m,
                Value = (decimal)Math.Max(0.25, Math.Min(10.0, initial.Duration)),
                Width = S(130),
                BackColor = th.CardBg,
                ForeColor = th.TextPri,
                Font = _font,
                Margin = new Padding(S(12), S(4), 0, S(4))
            };

            _fps = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = S(220),
                BackColor = th.CardBg,
                ForeColor = th.TextPri,
                Font = _font,
                Margin = new Padding(S(12), S(4), 0, S(4))
            };
            _fps.Items.Add("30 帧/秒（流畅 · 文件小）");
            _fps.Items.Add("60 帧/秒（超丝滑 · 耗时长一点）");
            _fps.SelectedIndex = initial.Fps == 60 ? 1 : 0;

            _res = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = S(220),
                BackColor = th.CardBg,
                ForeColor = th.TextPri,
                Font = _font,
                Margin = new Padding(S(12), S(4), 0, S(4))
            };
            _res.Items.Add("1080p 高清（推荐）");
            _res.Items.Add("720p 标清（生成更快）");
            _res.SelectedIndex = initial.TargetHeight <= 720 ? 1 : 0;

            AddRow(grid, 0, "切换时长（秒）", _dur, th, S);
            AddRow(grid, 1, "画面流畅度", _fps, th, S);
            AddRow(grid, 2, "导出清晰度", _res, th, S);
            root.Controls.Add(grid, 0, 2);

            /* ---- Row 3: 衔接方式选择 ---- */
            var modeBox = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = th.PaneBg,
                Margin = new Padding(0, 0, 0, S(14))
            };
            modeBox.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int r = 0; r < 3; r++) modeBox.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            modeBox.Controls.Add(new Label
            {
                Text = "衔接进 PPT 的方式",
                Font = _fontBold,
                ForeColor = th.TextPri,
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(4))
            }, 0, 0);

            _rbInPlace = new RadioButton
            {
                Text = "放在当前页开场自动播完退场（推荐 · 不增加页数，删视频自动还原）",
                AutoSize = true,
                ForeColor = th.TextPri,
                Font = _font,
                Checked = initial.DeliveryMode != "bridge",
                Margin = new Padding(S(4), S(2), 0, S(4))
            };
            _rbBridge = new RadioButton
            {
                Text = "在两页之间插入自动跳过过渡页（编辑原页零遮挡，页数 +1）",
                AutoSize = true,
                ForeColor = th.TextPri,
                Font = _font,
                Checked = initial.DeliveryMode == "bridge",
                Margin = new Padding(S(4), S(2), 0, 0)
            };
            modeBox.Controls.Add(_rbInPlace, 0, 1);
            modeBox.Controls.Add(_rbBridge, 0, 2);
            root.Controls.Add(modeBox, 0, 3);

            /* ---- Row 4: 分割线 ---- */
            var divider = new Panel
            {
                Height = 1,
                Width = contentW,
                BackColor = th.Divider,
                Margin = new Padding(0, 0, 0, S(12))
            };
            root.Controls.Add(divider, 0, 4);

            /* ---- Row 5: 底部操作栏（左侧还原/暂隐，右侧取消/开始生成） ---- */
            var btnBar = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                MinimumSize = new Size(contentW, 0),
                BackColor = th.PaneBg,
                Margin = new Padding(0)
            };
            btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55f));
            btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45f));
            btnBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var leftBtns = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                BackColor = th.PaneBg,
                Margin = new Padding(0)
            };

            if (preview.HasExistingTransition)
            {
                var btnRestore = MakeButton("还原原切换", false, th, S);
                btnRestore.Margin = new Padding(0, 0, S(8), 0);
                btnRestore.Click += delegate
                {
                    ActionResult = "restore";
                    DialogResult = DialogResult.OK;
                    Close();
                };
                leftBtns.Controls.Add(btnRestore);

                if (preview.ExistingMode != "bridge")
                {
                    var btnVis = MakeButton(preview.ExistingHidden ? "恢复显示视频" : "暂隐便于编辑", false, th, S);
                    btnVis.Margin = new Padding(0);
                    btnVis.Click += delegate
                    {
                        ActionResult = "toggle_vis";
                        DialogResult = DialogResult.OK;
                        Close();
                    };
                    leftBtns.Controls.Add(btnVis);
                }
            }

            var rightBtns = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                BackColor = th.PaneBg,
                Margin = new Padding(0)
            };

            var btnOk = MakeButton(preview.HasExistingTransition ? "重新生成" : "开始生成", true, th, S);
            btnOk.Margin = new Padding(S(8), 0, 0, 0);
            btnOk.Click += delegate
            {
                Spec = new TransitionSpec
                {
                    DeliveryMode = _rbBridge.Checked ? "bridge" : "inplace",
                    Duration = (double)_dur.Value,
                    Fps = _fps.SelectedIndex == 1 ? 60 : 30,
                    TargetHeight = _res.SelectedIndex == 1 ? 720 : 1080,
                    OrigEntryEffect = preview.OrigEntryEffect
                };
                ActionResult = "ok";
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnCancel = MakeButton("取消", false, th, S);
            btnCancel.Margin = new Padding(0);
            btnCancel.Click += delegate
            {
                ActionResult = "cancel";
                DialogResult = DialogResult.Cancel;
                Close();
            };

            rightBtns.Controls.Add(btnOk);
            rightBtns.Controls.Add(btnCancel);

            btnBar.Controls.Add(leftBtns, 0, 0);
            btnBar.Controls.Add(rightBtns, 1, 0);
            root.Controls.Add(btnBar, 0, 5);

            AcceptButton = btnOk;
            CancelButton = btnCancel;
            Controls.Add(root);
        }

        private void AddRow(TableLayoutPanel grid, int row, string label, Control ctrl, OfficeTheme th, Func<int, int> S)
        {
            var lbl = new Label
            {
                Text = label,
                AutoSize = true,
                ForeColor = th.TextPri,
                Font = _font,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(6), S(8), S(6))
            };
            grid.Controls.Add(lbl, 0, row);
            grid.Controls.Add(ctrl, 1, row);
        }

        private Button MakeButton(string text, bool primary, OfficeTheme th, Func<int, int> S)
        {
            var btn = new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(primary ? S(104) : S(84), S(32)),
                Padding = new Padding(S(12), S(4), S(12), S(4)),
                FlatStyle = FlatStyle.Flat,
                Font = primary ? _fontBold : _font,
                BackColor = primary ? th.Accent : th.CardBg,
                ForeColor = primary ? Color.White : th.TextPri,
                UseVisualStyleBackColor = false,
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = primary ? 0 : 1;
            btn.FlatAppearance.BorderColor = th.BtnBorder;
            return btn;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _font.Dispose(); } catch { }
                try { _fontBold.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
