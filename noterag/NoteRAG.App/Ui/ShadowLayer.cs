using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>
    /// 无边框窗口的柔和投影层。
    ///
    /// 为什么需要它：主窗口是 FormBorderStyle.None + 圆角 Region。这种窗口系统既不给描边、
    /// 也不给投影（CS_DROPSHADOW 只能拿到极窄的一圈），于是它和别的窗口叠在一起时，
    /// 白色对白色，边界看不出来。0.5.6 试过「1px 外缘线 + CS_DROPSHADOW」，仍然不够。
    ///
    /// 做法：另开一个**独立的、点击穿透的**分层窗口（layered window）贴在主窗口正下方，
    /// 用 UpdateLayeredWindow 画一张模糊过的黑色圆角矩形当投影。
    ///
    /// ★ 失败模式是安全的（这是选它的主要理由）：全部逻辑包在 try/catch 里，
    ///   任何一步不成功（系统不支持分层窗口、GDI+ 出错、句柄创建失败……）就整体放弃，
    ///   结果是「没有投影」，而不是「窗口坏掉」。它不参与主窗口的布局、不抢焦点、
    ///   不接鼠标，主窗口的拖动/缩放/最大化行为完全不受影响。
    ///
    /// ★ 为什么用 Form 当宿主：省掉自己 RegisterClass / 建消息循环那一整套，
    ///   句柄生命周期由 WinForms 管；真正显示的内容靠 UpdateLayeredWindow 直接喂位图，
    ///   WinForms 自身的绘制结果在分层窗口上不会被显示，所以不需要额外压制重绘。
    ///
    /// ★ 为什么投影颜色必须是纯黑：UpdateLayeredWindow 配 AC_SRC_ALPHA 要求源位图的
    ///   颜色通道**预乘** alpha。GDI+ 的 32bppArgb 不是预乘的。纯黑(0,0,0) 乘任何 alpha
    ///   仍是 (0,0,0)，于是"不预乘"和"预乘"在这里恰好等价，这个坑自然绕开了。
    ///   换成别的颜色就必须手工预乘，否则投影会发白。
    /// </summary>
    internal sealed class ShadowLayer : IDisposable
    {
        // ---- 窗口扩展样式 ----
        private const int WS_EX_LAYERED     = 0x00080000;  // 分层窗口（UpdateLayeredWindow 的前提）
        private const int WS_EX_TRANSPARENT = 0x00000020;  // 鼠标点击穿透
        private const int WS_EX_NOACTIVATE  = 0x08000000;  // 不抢焦点
        private const int WS_EX_TOOLWINDOW  = 0x00000080;  // 不进 Alt+Tab / 任务栏

        // ---- UpdateLayeredWindow ----
        private const int ULW_ALPHA = 0x00000002;
        private const byte AC_SRC_OVER = 0x00;
        private const byte AC_SRC_ALPHA = 0x01;

        // ---- SetWindowPos ----
        private const int SWP_NOACTIVATE    = 0x0010;
        private const int SWP_SHOWWINDOW    = 0x0040;
        private const int SWP_NOOWNERZORDER = 0x0200;

        private const int SW_HIDE = 0;

        // ---- 投影外观 ----
        // 缩略图倍率与最大不透明度与 DPI 无关；扩散距离/圆角/模糊半径是"像素"，必须按 DPI 换算，
        // 否则 150% 屏上窗口变大了、投影还是那么窄，看起来像贴了一层铁片。
        private const int Scale = 4;      // 模糊在 1/4 缩略图上做，再放大：快，而且放大本身就带平滑
        private static int Spread { get { return Theme.S(16); } }   // 投影向外扩散的像素数（= 缩略图里的边距 × Scale）
        private static int Radius { get { return Theme.S(12); } }   // 与主窗口圆角同量级，让投影形状贴合窗口
        private const int MaxAlpha = 92;  // 贴边处的不透明度（0-255）
        private static int BlurRadius { get { return Math.Max(2, Theme.S(2)); } } // 缩略图上的盒式模糊半径，3 遍 ≈ 高斯
        private const int BlurPasses = 3;

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct SIZE { public int CX; public int CY; }

        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        private struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref POINT pptDst,
            ref SIZE psize, IntPtr hdcSrc, ref POINT pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int X, int Y, int cx, int cy, int uFlags);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr h);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr h);

        /// <summary>只提供句柄的宿主窗口：不可见、不激活、不接鼠标。</summary>
        private sealed class Host : Form
        {
            protected override CreateParams CreateParams
            {
                get
                {
                    CreateParams cp = base.CreateParams;
                    cp.ExStyle |= WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW;
                    return cp;
                }
            }

            // 即便被"显示"，也不要抢主窗口的焦点
            protected override bool ShowWithoutActivation { get { return true; } }
        }

        private readonly Form _owner;
        private Host _host;
        private bool _attached;
        private bool _ok;

        private Bitmap _bitmap;       // 缓存的投影位图，尺寸没变就复用
        private int _bitW, _bitH;     // 该位图对应的"窗口尺寸"
        private int _offX, _offY;     // 位图相对窗口左上角的偏移（负值 = 向外扩）

        public ShadowLayer(Form owner)
        {
            _owner = owner;
        }

        /// <summary>挂上事件并首次显示投影。</summary>
        public void Attach()
        {
            if (_attached || _owner == null) return;
            _attached = true;
            try
            {
                _host = new Host();
                _host.ShowInTaskbar = false;
                _host.StartPosition = FormStartPosition.Manual;
                _host.FormBorderStyle = FormBorderStyle.None;
                _host.BackColor = Color.Black;
                _host.Bounds = new Rectangle(-32000, -32000, 1, 1);

                // ★ 这里必须先把 Handle 取出来 ★
                // 只读一次 Handle 属性就会触发 WinForms 建窗口；不这么做，
                // UpdateLayeredWindow 没有句柄可画，投影永远不出现。
                IntPtr h = _host.Handle;
                if (h == IntPtr.Zero) { _ok = false; return; }

                _ok = true;

                _owner.Move += OnGeometryChanged;
                _owner.Resize += OnGeometryChanged;
                _owner.SizeChanged += OnGeometryChanged;
                _owner.LocationChanged += OnGeometryChanged;
                _owner.VisibleChanged += OnGeometryChanged;
                _owner.Activated += OnGeometryChanged;

                Update();
            }
            catch
            {
                _ok = false;
            }
        }

        private void OnGeometryChanged(object sender, EventArgs e)
        {
            Update();
        }

        public bool Suppressed { get; set; }

        /// <summary>重算并重画投影。任何时候出错就整体停摆（退化为"没有投影"）。</summary>
        public void Update()
        {
            if (!_ok || _host == null || _owner == null) return;
            try
            {
                IntPtr h = _host.Handle;
                if (h == IntPtr.Zero) return;

                // 最大化 / 最小化 / 隐藏 / 贴边侧边栏模式时不画浮动投影
                if (Suppressed || !_owner.Visible || _owner.WindowState != FormWindowState.Normal)
                {
                    ShowWindow(h, SW_HIDE);
                    return;
                }

                int w = _owner.Width;
                int ht = _owner.Height;
                if (w <= 0 || ht <= 0) return;

                if (_bitmap == null || _bitW != w || _bitH != ht)
                {
                    Bitmap nb = Build(w, ht);
                    Bitmap ob = _bitmap;
                    _bitmap = nb;
                    _bitW = w;
                    _bitH = ht;
                    if (ob != null) ob.Dispose();
                }

                Point screen = _owner.PointToScreen(Point.Empty);
                POINT dst = new POINT();
                dst.X = screen.X + _offX;
                dst.Y = screen.Y + _offY;

                SIZE size = new SIZE();
                size.CX = _bitmap.Width;
                size.CY = _bitmap.Height;

                POINT src = new POINT();
                src.X = 0;
                src.Y = 0;

                BLENDFUNCTION bf = new BLENDFUNCTION();
                bf.BlendOp = AC_SRC_OVER;
                bf.BlendFlags = 0;
                bf.SourceConstantAlpha = 255;
                bf.AlphaFormat = AC_SRC_ALPHA;

                IntPtr screenDc = GetDC(IntPtr.Zero);
                if (screenDc == IntPtr.Zero) return;
                IntPtr memDc = CreateCompatibleDC(screenDc);
                if (memDc == IntPtr.Zero) { ReleaseDC(IntPtr.Zero, screenDc); return; }
                IntPtr hBmp = IntPtr.Zero;
                IntPtr hOld = IntPtr.Zero;
                try
                {
                    hBmp = _bitmap.GetHbitmap(Color.FromArgb(0));  // 保留 alpha，必须传 Color.FromArgb(0)
                    hOld = SelectObject(memDc, hBmp);
                    if (!UpdateLayeredWindow(h, screenDc, ref dst, ref size, memDc, ref src, 0, ref bf, ULW_ALPHA))
                        return;
                }
                finally
                {
                    if (hOld != IntPtr.Zero) SelectObject(memDc, hOld);
                    if (hBmp != IntPtr.Zero) DeleteObject(hBmp);
                    DeleteDC(memDc);
                    ReleaseDC(IntPtr.Zero, screenDc);
                }

                // ★ 用主窗口做 z 序锚点，把投影钉在它**正下方** ★
                // 不能用 Owner（被拥有的窗口永远在拥有者**上方**，正好相反）。
                // 也不带 SWP_SHOWWINDOW 之外的激活标志，避免抢焦点。
                SetWindowPos(h, _owner.Handle, dst.X, dst.Y, size.CX, size.CY,
                    SWP_NOACTIVATE | SWP_NOOWNERZORDER | SWP_SHOWWINDOW);
            }
            catch
            {
                _ok = false;
            }
        }

        /// <summary>生成投影位图：小图圆角填充 → 模糊 alpha → 放大。</summary>
        private Bitmap Build(int w, int h)
        {
            int sw = (w + 2 * Spread) / Scale + 1;
            int sh = (h + 2 * Spread) / Scale + 1;
            int sp = Math.Max(1, Spread / Scale);          // 4（Spread=16, Scale=4）
            int sr = Math.Max(1, Radius / Scale);          // 3

            using (Bitmap small = new Bitmap(sw, sh, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(small))
                {
                    g.Clear(Color.Transparent);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    using (GraphicsPath p = Shape.Rounded(new Rectangle(sp, sp, sw - 2 * sp, sh - 2 * sp), sr))
                    using (SolidBrush b = new SolidBrush(Color.FromArgb(MaxAlpha, 0, 0, 0)))
                        g.FillPath(b, p);
                }

                BlurAlpha(small, BlurRadius, BlurPasses);

                Bitmap full = new Bitmap(sw * Scale, sh * Scale, PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(full))
                {
                    g.Clear(Color.Transparent);
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.DrawImage(small, new Rectangle(0, 0, full.Width, full.Height));
                }

                // 让投影相对窗口居中，抹掉 sw/sh 向上取整引入的几像素不对称
                _offX = -((full.Width - w) / 2);
                _offY = -((full.Height - h) / 2);
                return full;
            }
        }

        /// <summary>
        /// 只模糊 alpha 通道。
        /// 颜色是纯黑、只需 alpha 参与运算，所以不用去动 RGB —— 见类头关于预乘的说明。
        /// </summary>
        private static void BlurAlpha(Bitmap bmp, int radius, int passes)
        {
            int w = bmp.Width;
            int h = bmp.Height;
            BitmapData bd = bmp.LockBits(new Rectangle(0, 0, w, h),
                ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                int stride = bd.Stride;
                byte[] buf = new byte[stride * h];
                Marshal.Copy(bd.Scan0, buf, 0, buf.Length);

                float[] a = new float[w * h];
                for (int y = 0; y < h; y++)
                {
                    int row = y * stride;
                    int orow = y * w;
                    for (int x = 0; x < w; x++) a[orow + x] = buf[row + x * 4 + 3];
                }

                float[] tmp = new float[w * h];
                for (int i = 0; i < passes; i++)
                {
                    BoxH(a, tmp, w, h, radius);
                    BoxV(tmp, a, w, h, radius);
                }

                for (int y = 0; y < h; y++)
                {
                    int row = y * stride;
                    int orow = y * w;
                    for (int x = 0; x < w; x++)
                    {
                        int v = (int)(a[orow + x] + 0.5f);
                        if (v < 0) v = 0;
                        else if (v > 255) v = 255;
                        buf[row + x * 4 + 3] = (byte)v;
                    }
                }

                Marshal.Copy(buf, 0, bd.Scan0, buf.Length);
            }
            finally
            {
                bmp.UnlockBits(bd);
            }
        }

        private static int Clamp(int v, int lo, int hi)
        {
            return v < lo ? lo : (v > hi ? hi : v);
        }

        private static void BoxH(float[] src, float[] dst, int w, int h, int r)
        {
            int span = 2 * r + 1;
            for (int y = 0; y < h; y++)
            {
                int row = y * w;
                float sum = 0f;
                for (int x = -r; x <= r; x++) sum += src[row + Clamp(x, 0, w - 1)];
                for (int x = 0; x < w; x++)
                {
                    dst[row + x] = sum / span;
                    sum -= src[row + Clamp(x - r, 0, w - 1)];
                    sum += src[row + Clamp(x + r + 1, 0, w - 1)];
                }
            }
        }

        private static void BoxV(float[] src, float[] dst, int w, int h, int r)
        {
            int span = 2 * r + 1;
            for (int x = 0; x < w; x++)
            {
                float sum = 0f;
                for (int y = -r; y <= r; y++) sum += src[Clamp(y, 0, h - 1) * w + x];
                for (int y = 0; y < h; y++)
                {
                    dst[y * w + x] = sum / span;
                    sum -= src[Clamp(y - r, 0, h - 1) * w + x];
                    sum += src[Clamp(y + r + 1, 0, h - 1) * w + x];
                }
            }
        }

        public void Dispose()
        {
            if (_owner != null && _attached && _ok)
            {
                try
                {
                    _owner.Move -= OnGeometryChanged;
                    _owner.Resize -= OnGeometryChanged;
                    _owner.SizeChanged -= OnGeometryChanged;
                    _owner.LocationChanged -= OnGeometryChanged;
                    _owner.VisibleChanged -= OnGeometryChanged;
                    _owner.Activated -= OnGeometryChanged;
                }
                catch { }
            }
            _attached = false;
            _ok = false;
            if (_bitmap != null) { try { _bitmap.Dispose(); } catch { } _bitmap = null; }
            if (_host != null)
            {
                try
                {
                    IntPtr h = _host.Handle;
                    if (h != IntPtr.Zero) ShowWindow(h, SW_HIDE);
                    _host.Dispose();
                }
                catch { }
                _host = null;
            }
        }
    }
}
