using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>折叠面板：标题行 + 内容面板，点击标题切换显隐，箭头 ▾/▸。</summary>
    public class CollapsiblePanel : Panel
    {
        private bool _expanded;
        // 设计像素（44/150）→ 构造时按 DPI 换算（Theme.Scale 在 Program.Main 里已就绪）。
        private int _headerHeight = Theme.S(44);
        private int _contentHeight = Theme.S(150);

        public string HeaderText = "高级设置（一般不用改）";
        public Panel Content;

        public event EventHandler ExpandedChanged;

        public CollapsiblePanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Surface;
            Cursor = Cursors.Hand;

            Content = new Panel();
            Content.BackColor = Theme.Surface;
            Content.Visible = false;
            Content.Location = new Point(1, _headerHeight);
            Controls.Add(Content);

            Height = _headerHeight;
        }

        public bool Expanded
        {
            get { return _expanded; }
            set { SetExpanded(value); }
        }

        public int ContentHeight
        {
            get { return _contentHeight; }
            set { _contentHeight = value; if (_expanded) Height = _headerHeight + value; }
        }

        private void SetExpanded(bool v)
        {
            if (_expanded == v) return;
            _expanded = v;
            Content.Visible = v;
            Height = _headerHeight + (v ? _contentHeight : 0);
            Invalidate();
            if (ExpandedChanged != null) ExpandedChanged(this, EventArgs.Empty);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Y < _headerHeight) SetExpanded(!_expanded);
            base.OnMouseDown(e);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (Content == null) return;
            Content.Bounds = new Rectangle(1, _headerHeight, Math.Max(1, Width - 2), Math.Max(1, Height - _headerHeight));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath p = Shape.Rounded(r, Theme.RadiusPx))
            {
                using (SolidBrush b = new SolidBrush(Theme.Surface)) g.FillPath(b, p);
                using (Pen pen = new Pen(Theme.Line, Theme.LineW)) g.DrawPath(pen, p);
            }

            TextRenderer.DrawText(g, HeaderText, Theme.FontSecondary, new Rectangle(Theme.S(15), 0, Width - Theme.S(40), _headerHeight),
                Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);

            // 箭头
            string arrow = _expanded ? "\u25B4" : "\u25BE";
            TextRenderer.DrawText(g, arrow, Theme.FontSmall, new Rectangle(Width - Theme.S(30), 0, Theme.S(18), _headerHeight),
                Theme.Text3, TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);

            if (_expanded)
            {
                using (Pen pen = new Pen(Theme.Line, Theme.LineW))
                    g.DrawLine(pen, 1, _headerHeight, Width - 2, _headerHeight);
            }
        }
    }
}
