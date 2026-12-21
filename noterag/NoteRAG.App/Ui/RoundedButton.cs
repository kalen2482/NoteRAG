using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>圆角按钮：主色实心 / 幽灵边框；含 hover 与禁用态。</summary>
    public class RoundedButton : Control
    {
        private bool _hover;
        private bool _primary = true;
        // 设计像素半径（8），绘制时再乘 DPI 缩放 —— 见 OnPaint 里的 Theme.S(_radius)。
        private int _radius = Theme.Radius;

        public bool Primary { get { return _primary; } set { _primary = value; Invalidate(); } }
        public int Radius { get { return _radius; } set { _radius = value; Invalidate(); } }

        public RoundedButton()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Theme.FontSecondary;
            Cursor = Cursors.Hand;
            Height = Theme.S(34);
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath p = Shape.Rounded(r, Theme.S(_radius)))
            {
                if (_primary)
                {
                    Color fill = Enabled ? (_hover ? Theme.PrimaryHover : Theme.Primary) : Theme.DisabledPrimary;
                    using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
                }
                else
                {
                    Color fill = (_hover && Enabled) ? Theme.Bg : Theme.Surface;
                    using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
                    Color bc = (_hover && Enabled) ? Theme.Primary : Theme.Line2;
                    using (Pen pen = new Pen(bc, Theme.LineW)) g.DrawPath(pen, p);
                }
            }

            Color fore;
            if (_primary) fore = Enabled ? Theme.Surface : Theme.Surface;
            else fore = Enabled ? Theme.Text : Theme.Text3;

            TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Width, Height), fore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
        }
    }
}
