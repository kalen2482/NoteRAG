using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>细进度条：6px 高，底 Line，前景 Primary，胶囊圆角。</summary>
    public class ProgressBar : Control
    {
        private double _value;

        public double Value
        {
            get { return _value; }
            set
            {
                double v = value;
                if (v < 0) v = 0;
                if (v > 100) v = 100;
                if (Math.Abs(v - _value) < 0.01) return;
                _value = v;
                Invalidate();
            }
        }

        public ProgressBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = Theme.S(6);
            BackColor = Theme.Line;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);

            int h = Height;
            using (GraphicsPath p = Shape.Pill(new Rectangle(0, 0, Width, h)))
            using (SolidBrush b = new SolidBrush(Theme.Line)) g.FillPath(b, p);

            int w = (int)Math.Round(Width * _value / 100.0);
            if (w > 0)
            {
                if (w < h) w = h;
                using (GraphicsPath p = Shape.Pill(new Rectangle(0, 0, w, h)))
                using (SolidBrush b = new SolidBrush(Theme.Primary)) g.FillPath(b, p);
            }
        }
    }
}
