using System;
using System.Drawing;
using System.Windows.Forms;

namespace LiquidGlassAddin
{
    /// <summary>录制动画的设置面板（P1：方向 + 位移 + 旋转 + 时长 + 缓动）。</summary>
    internal class AnimForm : Form
    {
        private ComboBox _move, _ease;
        private NumericUpDown _dist, _rot, _dur;
        private CheckBox _keep;

        internal AnimSpec Spec;

        internal static AnimSpec Ask()
        {
            using (var f = new AnimForm())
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

        internal AnimForm()
        {
            Text = "录制液态玻璃动画";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false;
            ClientSize = new Size(376, 268);
            Font = new Font("Microsoft YaHei UI", 9f);

            int y = 16;

            AddLabel("运动方向", y);
            _move = new ComboBox();
            _move.DropDownStyle = ComboBoxStyle.DropDownList;
            _move.SetBounds(126, y - 3, 230, 26);
            _move.Items.AddRange(new object[] { "向右平移", "向左平移", "向下平移", "向上平移", "原地旋转" });
            _move.SelectedIndex = 0;
            Controls.Add(_move);
            y += 36;

            AddLabel("位移（页面 %）", y);
            _dist = Num(0, 100, 1, 55, 0);
            _dist.SetBounds(126, y - 3, 90, 26);
            Controls.Add(_dist);
            var tip1 = new Label();
            tip1.Text = "占幻灯片宽（或高）的比例";
            tip1.ForeColor = SystemColors.GrayText;
            tip1.SetBounds(222, y + 2, 160, 20);
            Controls.Add(tip1);
            y += 36;

            AddLabel("旋转角度（度）", y);
            _rot = Num(-360, 360, 1, 0, 0);
            _rot.SetBounds(126, y - 3, 90, 26);
            Controls.Add(_rot);
            var tip2 = new Label();
            tip2.Text = "从 0 转到这个角度";
            tip2.ForeColor = SystemColors.GrayText;
            tip2.SetBounds(222, y + 2, 160, 20);
            Controls.Add(tip2);
            y += 36;

            AddLabel("时长（秒）", y);
            _dur = Num(0.5m, 20m, 0.5m, 3m, 1);
            _dur.SetBounds(126, y - 3, 90, 26);
            Controls.Add(_dur);
            y += 36;

            AddLabel("缓动", y);
            _ease = new ComboBox();
            _ease.DropDownStyle = ComboBoxStyle.DropDownList;
            _ease.SetBounds(126, y - 3, 140, 26);
            _ease.Items.AddRange(new object[] { "缓入缓出", "匀速" });
            _ease.SelectedIndex = 0;
            Controls.Add(_ease);
            y += 34;

            _keep = new CheckBox();
            _keep.Text = "保留原玻璃（隐藏，可在选择窗格里恢复）";
            _keep.Checked = true;
            _keep.SetBounds(126, y, 240, 24);
            Controls.Add(_keep);

            var ok = new Button();
            ok.Text = "开始录制";
            ok.SetBounds(196, 228, 100, 28);
            ok.Click += delegate
            {
                Spec = new AnimSpec
                {
                    Move = new[] { "right", "left", "down", "up", "spin" }[_move.SelectedIndex],
                    DistPct = (double)_dist.Value,
                    RotDeg = (double)_rot.Value,
                    Dur = (double)_dur.Value,
                    EaseInOut = _ease.SelectedIndex == 0,
                    KeepOriginal = _keep.Checked
                };
                DialogResult = DialogResult.OK;
                Close();
            };
            Controls.Add(ok);

            var cancel = new Button();
            cancel.Text = "取消";
            cancel.SetBounds(302, 228, 60, 28);
            cancel.DialogResult = DialogResult.Cancel;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }

        private void AddLabel(string text, int y)
        {
            var l = new Label();
            l.Text = text;
            l.SetBounds(18, y + 2, 104, 22);
            Controls.Add(l);
        }

        private static NumericUpDown Num(decimal min, decimal max, decimal step, decimal val, int decimals)
        {
            var n = new NumericUpDown();
            n.Minimum = min; n.Maximum = max; n.Increment = step; n.Value = val;
            n.DecimalPlaces = decimals;
            return n;
        }
    }

    /// <summary>录制期间的模态进度窗口：只负责"别让用户以为卡死"，真正的活在后台线程。</summary>
    internal class AnimProgress : Form
    {
        internal AnimProgress(int frames, int w, int h)
        {
            Text = "正在录制动画";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false;
            ControlBox = false;
            ClientSize = new Size(360, 116);
            Font = new Font("Microsoft YaHei UI", 9f);

            var l = new Label();
            l.Text = "逐帧渲染并合成视频…（" + frames + " 帧 / " + w + "×" + h + "）";
            l.SetBounds(18, 20, 320, 22);
            Controls.Add(l);

            var bar = new ProgressBar();
            bar.Style = ProgressBarStyle.Marquee;
            bar.MarqueeAnimationSpeed = 30;
            bar.SetBounds(18, 50, 324, 18);
            Controls.Add(bar);

            var tip = new Label();
            tip.Text = "玻璃参数越多、帧数越多，需要的时间越长。";
            tip.ForeColor = SystemColors.GrayText;
            tip.SetBounds(18, 76, 324, 20);
            Controls.Add(tip);
        }
    }
}
