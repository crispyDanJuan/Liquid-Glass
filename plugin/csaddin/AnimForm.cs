using System;
using System.Drawing;
using System.Windows.Forms;

namespace LiquidGlassAddin
{
    /// <summary>录制动画的设置面板：方向 / 位移 / 旋转 / 时长（速度）/ 缓动。</summary>
    public class AnimForm : Form
    {
        private ComboBox _move, _ease;
        private NumericUpDown _dist, _rot, _dur, _strength;
        private CheckBox _keep;
        private Label _speed;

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

        public AnimForm()
        {
            Text = "录制液态玻璃动画";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false;
            ClientSize = new Size(392, 296);
            Font = new Font("Microsoft YaHei UI", 9f);

            int y = 16;

            AddLabel("运动方向", y);
            _move = new ComboBox();
            _move.DropDownStyle = ComboBoxStyle.DropDownList;
            _move.SetBounds(130, y - 3, 236, 26);
            _move.Items.AddRange(new object[] { "向右平移", "向左平移", "向下平移", "向上平移", "原地旋转" });
            _move.SelectedIndex = 0;
            Controls.Add(_move);
            y += 36;

            AddLabel("位移（页面 %）", y);
            _dist = Num(0, 100, 1, 55, 0);
            _dist.SetBounds(130, y - 3, 90, 26);
            _dist.ValueChanged += delegate { UpdateSpeed(); };
            Controls.Add(_dist);
            AddHint("占页面宽 / 高的比例", 226, y);
            y += 36;

            AddLabel("旋转角度（度）", y);
            _rot = Num(-360, 360, 1, 0, 0);
            _rot.SetBounds(130, y - 3, 90, 26);
            Controls.Add(_rot);
            AddHint("从 0 转到这个角度", 226, y);
            y += 36;

            AddLabel("时长（秒）", y);
            _dur = Num(0.3m, 30m, 0.1m, 3m, 1);
            _dur.SetBounds(130, y - 3, 90, 26);
            _dur.ValueChanged += delegate { UpdateSpeed(); };
            Controls.Add(_dur);
            _speed = new Label();
            _speed.ForeColor = SystemColors.GrayText;
            _speed.SetBounds(226, y + 2, 170, 20);
            Controls.Add(_speed);
            y += 36;

            AddLabel("缓动", y);
            _ease = new ComboBox();
            _ease.DropDownStyle = ComboBoxStyle.DropDownList;
            _ease.SetBounds(130, y - 3, 104, 26);
            _ease.Items.AddRange(new object[] { "匀速", "缓入（尾快）", "缓出（头快）", "缓入缓出" });
            _ease.SelectedIndex = 0;
            Controls.Add(_ease);

            var l2 = new Label();
            l2.Text = "强度";
            l2.SetBounds(244, y + 2, 36, 20);
            Controls.Add(l2);

            _strength = Num(0, 100, 10, 100, 0);
            _strength.SetBounds(282, y - 3, 60, 26);
            Controls.Add(_strength);
            y += 38;

            _keep = new CheckBox();
            _keep.Text = "保留原玻璃（隐藏原件）";
            _keep.Checked = true;
            _keep.SetBounds(130, y, 250, 24);
            Controls.Add(_keep);

            var ok = new Button();
            ok.Text = "开始录制";
            ok.SetBounds(212, 252, 100, 28);
            ok.Click += delegate
            {
                Spec = new AnimSpec
                {
                    Move = new[] { "right", "left", "down", "up", "spin" }[_move.SelectedIndex],
                    DistPct = (double)_dist.Value,
                    RotDeg = (double)_rot.Value,
                    Dur = (double)_dur.Value,
                    Ease = new[] { "linear", "in", "out", "inout" }[_ease.SelectedIndex],
                    EaseStrength = (double)_strength.Value / 100.0,
                    KeepOriginal = _keep.Checked
                };
                DialogResult = DialogResult.OK;
                Close();
            };
            Controls.Add(ok);

            var cancel = new Button();
            cancel.Text = "取消";
            cancel.SetBounds(318, 252, 60, 28);
            cancel.DialogResult = DialogResult.Cancel;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;

            UpdateSpeed();
        }

        /// <summary>把"位移 + 时长"翻译成看得懂的速度，省得用户自己算。</summary>
        private void UpdateSpeed()
        {
            if (_speed == null || _dist == null || _dur == null) return;
            double v = (double)_dist.Value / Math.Max(0.1, (double)_dur.Value);
            _speed.Text = "≈ " + v.ToString("0.0") + " % 页面 / 秒";
        }

        private void AddLabel(string text, int y)
        {
            var l = new Label();
            l.Text = text;
            l.SetBounds(18, y + 2, 108, 22);
            Controls.Add(l);
        }

        private void AddHint(string text, int x, int y)
        {
            var l = new Label();
            l.Text = text;
            l.ForeColor = SystemColors.GrayText;
            l.SetBounds(x, y + 2, 160, 20);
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
