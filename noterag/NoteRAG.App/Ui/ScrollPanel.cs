using System;
using System.Drawing;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>
    /// 对话滚动区（v0.5.11）。
    ///
    /// 为什么要单独做一个，而不是直接用 Panel + AutoScroll：
    ///   1) 原生 AutoScroll 的滚轮步长由内部滚动条决定，拿不到也改不了，
    ///      在"一屏是一大段文字"的对话里手感发木，一格挪多少全看运气；
    ///   2) 没有过渡，一格一格硬跳，长回答读起来很累。
    /// 这里直接接管 WM_MOUSEWHEEL：按"一次 3 行正文"换像素，再用定时器做一小段缓动。
    /// 手动拖动滚动条 / 按下鼠标时不参与动画，避免和用户抢控制权。
    /// </summary>
    internal class ScrollPanel : Panel
    {
        private const int WM_MOUSEWHEEL = 0x020A;
        private const int WM_SETREDRAW = 0x000B;

        [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        private Timer _anim;
        private int _target = -1;
        private int _cur;

        public ScrollPanel()
        {
            // 自绘界面里滚动最怕闪，双缓冲必须有
            SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, true);
            UpdateStyles();
        }

        /// <summary>探针用：可靠地开关双缓冲（构造后调用，显式 UpdateStyles）。</summary>
        public void SetDb(bool on)
        {
            SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, on);
            UpdateStyles();
        }

        /// <summary>
        /// ★ 0.5.40：整段重排期间挂起绘制。
        ///
        /// 流式回答时，每来一段文字就要"改高度 → 改滚动位置 → 挪气泡"。
        /// 这三步里每一步都会让 Windows 立刻把中间状态刷到屏幕上：
        /// 先按旧偏移画一帧、再滚走、再把气泡挪到新位置 —— 旧位置那份内容没人擦，
        /// 于是在屏幕上叠成"同一份内容重复好几遍"的残影。
        ///
        /// WM_SETREDRAW(FALSE) 会让**本控件及其所有子控件**停止重绘，
        /// 等布局全部算完再打开并从整块重画，屏幕上就只会出现"最终那正确的一帧"。
        /// 这是 WinForms 里做原子更新的标准做法。
        /// </summary>
        public void BeginBulkPaint()
        {
            if (IsHandleCreated) SendMessage(Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero);
        }

        /// <summary>结束批量绘制：恢复重绘并立刻整块重画一帧。</summary>
        public void EndBulkPaint()
        {
            if (!IsHandleCreated) return;
            SendMessage(Handle, WM_SETREDRAW, (IntPtr)1, IntPtr.Zero);
            Invalidate(true);
            Update();       // 同步画完，不留"待重绘"的中间态
        }

        /// <summary>当前滚动位置（像素，向下为正）。</summary>
        public int ScrollY { get { return -AutoScrollPosition.Y; } }

        public int MaxScroll
        {
            get
            {
                int m = AutoScrollMinSize.Height - ClientSize.Height;
                return m < 0 ? 0 : m;
            }
        }

        public void ScrollToBottom()
        {
            StopAnim();
            SetScroll(MaxScroll);
            if (_target >= 0) _target = ScrollY;
        }

        public void ScrollToTop()
        {
            StopAnim();
            SetScroll(0);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_MOUSEWHEEL)
            {
                // 高 16 位是有符号的滚轮增量（正=向上）
                int delta = (short)((long)m.WParam >> 16);
                int lines = SystemInformation.MouseWheelScrollLines;
                if (lines <= 0) lines = 3;              // 0 = 一次滚一屏，这里不做，统一按行
                int notches = delta / 120;
                if (notches == 0) notches = delta > 0 ? 1 : -1;

                int step = Theme.S(18) * lines;         // 一格滚轮 ≈ 3 行正文
                int cur = ScrollY;
                if (_target < 0) _target = cur;
                _target += -notches * step;

                int max = MaxScroll;
                if (_target < 0) _target = 0;
                if (_target > max) _target = max;

                if (_target != cur) StartAnim();
                return;                                 // 不再交给基类，避免二次滚动
            }
            base.WndProc(ref m);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            StopAnim();                                 // 用户上手了，动画让位
            base.OnMouseDown(e);
        }

        private void StartAnim()
        {
            if (_anim == null)
            {
                _anim = new Timer();
                _anim.Interval = 15;
                _anim.Tick += delegate { Tick(); };
            }
            _cur = ScrollY;
            if (!_anim.Enabled) _anim.Start();
        }

        private void StopAnim()
        {
            if (_anim != null && _anim.Enabled) _anim.Stop();
            _target = -1;
        }

        private void Tick()
        {
            // 内容在流式增长，目标位置可能已经越界
            int max = MaxScroll;
            if (_target > max) _target = max;
            if (_target < 0) _target = 0;

            int diff = _target - _cur;
            if (diff > -3 && diff < 3)
            {
                _cur = _target;
                SetScroll(_cur);
                if (_anim != null) _anim.Stop();
                return;
            }
            _cur += (int)Math.Round(diff * 0.38);
            SetScroll(_cur);
        }

        private void SetScroll(int y)
        {
            int max = MaxScroll;
            if (y < 0) y = 0;
            if (y > max) y = max;
            try { AutoScrollPosition = new Point(0, y); }
            catch { }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _anim != null) { _anim.Dispose(); _anim = null; }
            base.Dispose(disposing);
        }
    }
}
