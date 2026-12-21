using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>共享形状工具：圆角矩形 / 胶囊。所有自绘控件复用，避免重复代码。</summary>
    public static class Shape
    {
        public static GraphicsPath Rounded(Rectangle r, int radius)
        {
            GraphicsPath p = new GraphicsPath();
            if (r.Width <= 0 || r.Height <= 0) { p.AddRectangle(new Rectangle(r.X, r.Y, Math.Max(1, r.Width), Math.Max(1, r.Height))); return p; }
            int d = radius * 2;
            if (d <= 0) { p.AddRectangle(r); return p; }
            if (d > r.Width) d = r.Width;
            if (d > r.Height) d = r.Height;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        // 胶囊 = 半高圆角（999px 效果）
        public static GraphicsPath Pill(Rectangle r)
        {
            return Rounded(r, r.Height / 2);
        }

        // 线性混色：t=0 取 a，t=1 取 b
        public static Color Blend(Color a, Color b, double t)
        {
            if (t < 0) t = 0;
            if (t > 1) t = 1;
            int r = (int)Math.Round(a.R * (1 - t) + b.R * t);
            int g = (int)Math.Round(a.G * (1 - t) + b.G * t);
            int bl = (int)Math.Round(a.B * (1 - t) + b.B * t);
            return Color.FromArgb(r, g, bl);
        }
    }

    /// <summary>圆角卡片面板：白底 + 1px 圆角边框。</summary>
    public class CardPanel : Panel
    {
        private Color _fill = Theme.Surface;
        private Color _border = Theme.Line;
        // 设计像素半径（10），绘制时再乘 DPI 缩放。
        private int _radius = Theme.CardRadius;

        public Color FillColor { get { return _fill; } set { _fill = value; Invalidate(); } }
        public Color BorderColor { get { return _border; } set { _border = value; Invalidate(); } }
        public int Radius { get { return _radius; } set { _radius = value; Invalidate(); } }

        public CardPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Surface;
            Padding = new Padding(Theme.S(16), Theme.S(14), Theme.S(16), Theme.S(14));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Bg);
            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath p = Shape.Rounded(r, Theme.S(_radius)))
            {
                using (SolidBrush b = new SolidBrush(_fill)) g.FillPath(b, p);
                using (Pen pen = new Pen(_border, Theme.LineW)) g.DrawPath(pen, p);
            }
        }
    }

    /// <summary>圆角输入框容器：内部宿主一个无边框 TextBox，聚焦时边框变主色。</summary>
    public class RoundedField : Control
    {
        private bool _focused;
        private TextBox _inner;

        public TextBox Inner
        {
            get { return _inner; }
            set
            {
                _inner = value;
                if (_inner != null)
                {
                    _inner.BorderStyle = BorderStyle.None;
                    // ★ 0.5.36：原生 TextBox 用像素字号。给磅值会被按 96dpi 换算，
                    // 在 150% 屏幕上比同一行的自绘文字小掉 1/3 —— 这是"输入框里的字明显更小"的原因。
                    // （ChatPage 会在 Inner 赋值之后再覆盖成更大的输入字号，见那里的注释。）
                    _inner.Font = Theme.NativePt(11.5, FontStyle.Regular);
                    _inner.BackColor = Theme.Surface;
                    _inner.ForeColor = Theme.Text;
                    _inner.Enter += delegate { _focused = true; Invalidate(); };
                    _inner.Leave += delegate { _focused = false; Invalidate(); };
                }
            }
        }

        public RoundedField()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Surface;
            // 0.5.36：36 → 38，让 11.5pt 的输入文字上下各有余量。
            Height = Theme.S(38);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutInner();
        }

        public void LayoutInner()
        {
            if (_inner != null)
            {
                int h = _inner.Multiline ? Math.Max(Theme.S(20), Height - Theme.S(20)) : _inner.PreferredHeight;
                _inner.Bounds = new Rectangle(Theme.S(12), (Height - h) / 2, Math.Max(Theme.S(10), Width - Theme.S(24)), h);
            }
        }

        protected override void OnClick(EventArgs e)
        {
            if (_inner != null) _inner.Focus();
            base.OnClick(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);
            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath p = Shape.Rounded(r, Theme.S(7)))
            {
                using (SolidBrush b = new SolidBrush(Enabled ? Theme.Surface : Theme.Bg)) g.FillPath(b, p);
                Color bc = !Enabled ? Theme.Line : (_focused ? Theme.Primary : Theme.Line2);
                using (Pen pen = new Pen(bc, _focused ? Theme.Lw(1.5) : Theme.LineW)) g.DrawPath(pen, p);
            }
        }
    }
}
