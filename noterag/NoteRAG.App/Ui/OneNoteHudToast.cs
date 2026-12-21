using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>
    /// 面向 OneNote 窗口的无焦点悬浮轻提示胶囊（WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TOOLWINDOW）。
    /// 点击 OneNote 顶部 NoteRAG 按钮或触发快捷键时，在屏幕/OneNote 上方优雅浮现 2.2 秒，绝不抢走正在打字的光标焦点。
    /// </summary>
    public sealed class OneNoteHudToast : Form
    {
        private const int WS_EX_NOACTIVATE = 0x08000000;
        private const int WS_EX_TOOLWINDOW = 0x00000080;
        private const int WS_EX_TOPMOST = 0x00000008;
        private const int SW_SHOWNOACTIVATE = 4;

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private string _message = "";
        private readonly Timer _hideTimer;

        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST;
                return cp;
            }
        }

        public OneNoteHudToast()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.FromArgb(36, 27, 56);
            ForeColor = Color.White;
            DoubleBuffered = true;
            Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);

            _hideTimer = new Timer();
            _hideTimer.Interval = 2400;
            _hideTimer.Tick += delegate
            {
                _hideTimer.Stop();
                try { Hide(); } catch { }
            };
        }

        public void ShowHud(string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            _message = text;
            Size textSz = TextRenderer.MeasureText(_message, Font, new Size(620, 60), TextFormatFlags.SingleLine);
            int w = Math.Max(200, Math.Min(660, textSz.Width + 44));
            int h = 38;
            Size = new Size(w, h);

            using (GraphicsPath path = RoundedRect(new Rectangle(0, 0, w, h), 18))
            {
                Region old = Region;
                Region = new Region(path);
                if (old != null) old.Dispose();
            }

            Rectangle anchor = Screen.PrimaryScreen.WorkingArea;
            try
            {
                IntPtr fg = GetForegroundWindow();
                RECT r;
                if (fg != IntPtr.Zero && GetWindowRect(fg, out r) && (r.Right - r.Left) > 300)
                {
                    anchor = new Rectangle(r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top);
                }
            }
            catch { }

            Location = new Point(
                anchor.Left + (anchor.Width - w) / 2,
                anchor.Top + 118);

            Invalidate();
            ShowWindow(Handle, SW_SHOWNOACTIVATE);
            _hideTimer.Stop();
            _hideTimer.Start();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (LinearGradientBrush bg = new LinearGradientBrush(
                ClientRectangle,
                Color.FromArgb(88, 28, 135),
                Color.FromArgb(59, 7, 100),
                0f))
            {
                e.Graphics.FillRectangle(bg, ClientRectangle);
            }
            TextRenderer.DrawText(
                e.Graphics,
                _message,
                Font,
                ClientRectangle,
                Color.White,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }

        private static GraphicsPath RoundedRect(Rectangle r, int radius)
        {
            int d = radius * 2;
            GraphicsPath p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _hideTimer != null) _hideTimer.Dispose();
            base.Dispose(disposing);
        }
    }
}
