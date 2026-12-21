using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>左侧导航项：图标 + 文字；hover #EDEDF2，选中 PrimarySoft 底 + Primary 字。</summary>
    public class NavItem : Control
    {
        private bool _selected;
        private bool _hover;

        // 导航参数值固定字符串：chat | kb | settings | about
        public string PageKey = "chat";

        public bool Selected
        {
            get { return _selected; }
            set { if (_selected == value) return; _selected = value; Invalidate(); }
        }

        public NavItem()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Theme.FontBody;
            Cursor = Cursors.Hand;
            Height = Theme.S(40);
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Bg);

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            Color fg = _selected ? Theme.Primary : Theme.Text2;

            using (GraphicsPath p = Shape.Rounded(r, Theme.S(7)))
            {
                if (_selected)
                {
                    using (SolidBrush b = new SolidBrush(Theme.PrimarySoft)) g.FillPath(b, p);
                }
                else if (_hover)
                {
                    using (SolidBrush b = new SolidBrush(Theme.NavHover)) g.FillPath(b, p);
                }
            }

            RectangleF icon = new RectangleF(Theme.S(12), (Height - Theme.S(16)) / 2f, Theme.S(16), Theme.S(16));
            if (PageKey == "kb") Icons.DrawKnowledge(g, icon, fg);
            else if (PageKey == "settings") Icons.DrawSettings(g, icon, fg);
            else if (PageKey == "about") Icons.DrawAbout(g, icon, fg);
            else if (PageKey == "tools") Icons.DrawDoc(g, icon, fg);
            else Icons.DrawChat(g, icon, fg);

            Font f = _selected ? Theme.FontBodyBold : Theme.FontBody;
            TextRenderer.DrawText(g, Text, f, new Rectangle(Theme.S(38), 0, Width - Theme.S(46), Height), fg,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        }
    }
}
