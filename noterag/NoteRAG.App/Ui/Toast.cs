using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>全局 Toast 浮层：深色圆角条，2.4s 后淡出。由 MainForm 定位到窗口底部居中。</summary>
    public class Toast : Control
    {
        private Timer _timer;
        private int _ticks;
        private double _alpha;
        private const int HoldTicks = 40;   // 40 * 60ms ≈ 2.4s
        private const int FadeStep = 15;   // 淡出步进（%）

        public Toast()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Theme.FontBody;
            Visible = false;
            _timer = new Timer();
            _timer.Interval = 60;
            _timer.Tick += OnTick;
        }

        // 显示一条 Toast；parent 用于裁剪圆角区域
        public void ShowToast(string message)
        {
            Text = message == null ? "" : message;
            Size sz = TextRenderer.MeasureText(Text, Font);
            Width = sz.Width + Theme.S(40);
            Height = Theme.S(40);
            using (GraphicsPath p = Shape.Rounded(new Rectangle(0, 0, Width, Height), Theme.RadiusPx))
            {
                Region old = Region;
                Region = new Region(p);
                if (old != null) old.Dispose();
            }
            _alpha = 1.0;
            _ticks = 0;
            Visible = true;
            BringToFront();
            _timer.Stop();
            _timer.Start();
            Invalidate();
        }

        private void OnTick(object sender, EventArgs e)
        {
            _ticks++;
            if (_ticks > HoldTicks)
            {
                _alpha -= FadeStep / 100.0;
                if (_alpha <= 0)
                {
                    _alpha = 0;
                    _timer.Stop();
                    Visible = false;
                }
            }
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);

            Color bg = Blend(Theme.Surface, Theme.ToastBg, _alpha);
            using (GraphicsPath p = Shape.Rounded(new Rectangle(0, 0, Width, Height), Theme.RadiusPx))
            using (SolidBrush b = new SolidBrush(bg)) g.FillPath(b, p);

            Color fore = Blend(Theme.Surface, Theme.Surface, 1.0); // 白字
            TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Width, Height), fore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        }

        private static Color Blend(Color a, Color b, double t)
        {
            if (t < 0) t = 0;
            if (t > 1) t = 1;
            int r = (int)Math.Round(a.R * (1 - t) + b.R * t);
            int gg = (int)Math.Round(a.G * (1 - t) + b.G * t);
            int bb = (int)Math.Round(a.B * (1 - t) + b.B * t);
            return Color.FromArgb(r, gg, bb);
        }
    }
}
