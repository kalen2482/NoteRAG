using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace NoteRAG.App
{
    public enum PanelDisplayMode
    {
        DockedSidebar = 0,
        ExpandedWide = 1,
        Floating = 2
    }

    public enum DockSide
    {
        Right = 0,
        Left = 1
    }

    /// <summary>
    /// 追踪桌面版 OneNote 主窗口的真实可见边界（兼容多屏异构 DPI / 扩展屏，消除 Windows 隐形阴影缝隙），
    /// 支持左右双侧磁吸贴靠，通过 Win32 Owner 关系让 NoteRAG 原生级联在 OneNote 之上。
    /// </summary>
    public static class OneNoteDockTracker
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public uint dwFlags;
        }

        private const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;
        private const int GWL_HWNDPARENT = -8;
        private const int GWL_STYLE = -16;
        private const int WS_CAPTION = 0x00C00000;
        private const int WS_THICKFRAME = 0x00040000;
        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const int SW_MAXIMIZE = 3;
        private const int SW_RESTORE = 9;
        private const uint MONITOR_DEFAULTTONEAREST = 2;
        private const int SM_CXSIZEFRAME = 32;
        private const int SM_CXPADDEDBORDER = 92;
        private const int VK_LBUTTON = 0x01;

        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool IsZoomed(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("user32.dll")] private static extern int GetWindowTextLength(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
        [DllImport("user32.dll")] private static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);
        [DllImport("user32.dll")] private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);
        [DllImport("user32.dll")] private static extern int GetSystemMetrics(int nIndex);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll")] private static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] private static extern bool BringWindowToTop(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out RECT pvAttribute, int cbAttribute);

        [DllImport("user32.dll", EntryPoint = "SetWindowLong")]
        private static extern IntPtr SetWindowLong32(IntPtr hWnd, int nIndex, IntPtr dwNewLong);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);
        [DllImport("user32.dll", EntryPoint = "GetWindowLong")]
        private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtr")]
        private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

        private static int GetWindowStyle(IntPtr hWnd)
        {
            try
            {
                return IntPtr.Size == 8
                    ? unchecked((int)GetWindowLongPtr64(hWnd, GWL_STYLE).ToInt64())
                    : GetWindowLong32(hWnd, GWL_STYLE);
            }
            catch { return WS_CAPTION | WS_THICKFRAME; }
        }

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        public static bool IsLeftMouseButtonDown()
        {
            try { return (GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0; }
            catch { return false; }
        }

        public static void ApplyWindowBoundsNative(IntPtr hWnd, Rectangle bounds)
        {
            if (hWnd == IntPtr.Zero || bounds.Width <= 0 || bounds.Height <= 0) return;
            try
            {
                SetWindowPos(hWnd, IntPtr.Zero, bounds.Left, bounds.Top, bounds.Width, bounds.Height,
                    SWP_NOZORDER | SWP_NOACTIVATE);
            }
            catch { }
        }

        public class OneNoteWindowState
        {
            public bool Found;
            public bool Minimized;
            public bool Maximized;
            public IntPtr Handle;
            public uint ProcessId;
            public Rectangle VisibleBounds; // DWM 真实可见边界（不含隐形阴影）
            public Rectangle RawBounds;     // GetWindowRect 原始边界（用于调整 OneNote 尺寸）
            public Rectangle WorkArea;
            public Rectangle MonitorBounds; // 所在显示器完整物理/逻辑区域（含任务栏，用于识别 F11 真全屏）
            public bool TrueFullscreen;     // 是否处于覆盖任务栏的 F11 无边框真全屏
        }

        /// <summary>
        /// 仅认 OneNote 桌面版主编辑框架窗口（Framework::CFrame 且尺寸 ≥ 500x400），
        /// 严格排除清理进度条、启动画面、报错/安全模式恢复对话框（#32770 / NUIDialog 等）。
        /// </summary>
        public static bool IsMainOneNoteWindow(string className, int width, int height)
        {
            if (string.IsNullOrEmpty(className)) return false;
            if (!string.Equals(className.Trim(), "Framework::CFrame", StringComparison.OrdinalIgnoreCase))
                return false;
            return width >= 500 && height >= 400;
        }

        internal static bool ShouldLaunchNewOneNoteProcess(bool existingWindowFound)
        {
            return !existingWindowFound;
        }

        public static bool ActivateOneNoteWindow(IntPtr hWnd, bool minimized)
        {
            if (hWnd == IntPtr.Zero || !IsWindow(hWnd)) return false;
            try
            {
                if (minimized) ShowWindowAsync(hWnd, SW_RESTORE);
                uint ignoredPid;
                IntPtr fg = GetForegroundWindow();
                uint fgThread = fg == IntPtr.Zero ? 0 : GetWindowThreadProcessId(fg, out ignoredPid);
                uint targetThread = GetWindowThreadProcessId(hWnd, out ignoredPid);
                uint curThread = GetCurrentThreadId();
                bool attachedFg = false;
                bool attachedTarget = false;
                try
                {
                    if (fgThread != 0 && fgThread != curThread)
                        attachedFg = AttachThreadInput(curThread, fgThread, true);
                    if (targetThread != 0 && targetThread != curThread && targetThread != fgThread)
                        attachedTarget = AttachThreadInput(curThread, targetThread, true);
                    BringWindowToTop(hWnd);
                    SetForegroundWindow(hWnd);
                }
                finally
                {
                    if (attachedFg) AttachThreadInput(curThread, fgThread, false);
                    if (attachedTarget) AttachThreadInput(curThread, targetThread, false);
                }
                return true;
            }
            catch { return false; }
        }

        public static bool IsMainOneNoteWindowOpen()
        {
            OneNoteWindowState s = QueryOneNoteWindow();
            return s != null && s.Found;
        }

        public static OneNoteWindowState QueryOneNoteWindow()
        {
            OneNoteWindowState state = new OneNoteWindowState();
            state.WorkArea = Screen.PrimaryScreen != null ? Screen.PrimaryScreen.WorkingArea : new Rectangle(0, 0, 1280, 720);
            state.MonitorBounds = Screen.PrimaryScreen != null ? Screen.PrimaryScreen.Bounds : state.WorkArea;
            try
            {
                IntPtr found = IntPtr.Zero;
                EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
                {
                    if (!IsWindowVisible(hWnd)) return true;

                    // 先校验 Win32 窗口类名，彻底屏蔽 OneNote 启动进度条、报错/恢复对话框等非主窗口
                    StringBuilder cls = new StringBuilder(128);
                    if (GetClassName(hWnd, cls, cls.Capacity) <= 0) return true;
                    string className = cls.ToString();
                    if (!string.Equals(className, "Framework::CFrame", StringComparison.OrdinalIgnoreCase))
                        return true;

                    if (!IsIconic(hWnd))
                    {
                        RECT rc;
                        if (!GetWindowRect(hWnd, out rc)) return true;
                        if (!IsMainOneNoteWindow(className, rc.Right - rc.Left, rc.Bottom - rc.Top))
                            return true;
                    }

                    uint pid = 0;
                    GetWindowThreadProcessId(hWnd, out pid);
                    if (pid == 0) return true;
                    try
                    {
                        using (Process p = Process.GetProcessById((int)pid))
                        {
                            if (!string.Equals(p.ProcessName, "ONENOTE", StringComparison.OrdinalIgnoreCase))
                                return true;
                        }
                    }
                    catch { return true; }

                    found = hWnd;
                    return false;
                }, IntPtr.Zero);

                if (found != IntPtr.Zero && IsWindow(found))
                {
                    state.Found = true;
                    state.Handle = found;
                    uint foundPid = 0;
                    GetWindowThreadProcessId(found, out foundPid);
                    state.ProcessId = foundPid;
                    state.Minimized = IsIconic(found);
                    state.Maximized = IsZoomed(found);

                    RECT raw;
                    if (GetWindowRect(found, out raw))
                        state.RawBounds = Rectangle.FromLTRB(raw.Left, raw.Top, raw.Right, raw.Bottom);

                    // ★ 优先使用 Win32 MonitorFromWindow + GetMonitorInfo：返回的 rcWork 严格处于与 GetWindowRect/SetWindowPos 相同的坐标系，
                    // 彻底规避多屏异构 DPI（如主屏 175% + 扩展屏 100%）下 Screen.FromRectangle 与 DWM 物理坐标混用导致的严重错位。
                    IntPtr hMon = MonitorFromWindow(found, MONITOR_DEFAULTTONEAREST);
                    bool gotMonitor = false;
                    if (hMon != IntPtr.Zero)
                    {
                        MONITORINFO mi = new MONITORINFO();
                        mi.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
                        if (GetMonitorInfo(hMon, ref mi) && mi.rcWork.Right > mi.rcWork.Left && mi.rcWork.Bottom > mi.rcWork.Top)
                        {
                            state.WorkArea = Rectangle.FromLTRB(mi.rcWork.Left, mi.rcWork.Top, mi.rcWork.Right, mi.rcWork.Bottom);
                            if (mi.rcMonitor.Right > mi.rcMonitor.Left && mi.rcMonitor.Bottom > mi.rcMonitor.Top)
                                state.MonitorBounds = Rectangle.FromLTRB(mi.rcMonitor.Left, mi.rcMonitor.Top, mi.rcMonitor.Right, mi.rcMonitor.Bottom);
                            else
                                state.MonitorBounds = state.WorkArea;
                            gotMonitor = true;
                        }
                    }
                    if (!gotMonitor)
                    {
                        Screen scr = Screen.FromRectangle(state.RawBounds);
                        if (scr != null)
                        {
                            state.WorkArea = scr.WorkingArea;
                            state.MonitorBounds = scr.Bounds;
                        }
                    }

                    RECT vis;
                    int hr = -1;
                    try { hr = DwmGetWindowAttribute(found, DWMWA_EXTENDED_FRAME_BOUNDS, out vis, Marshal.SizeOf(typeof(RECT))); }
                    catch { vis = raw; }

                    Rectangle dwmRect = (hr == 0 && vis.Right > vis.Left && vis.Bottom > vis.Top)
                        ? Rectangle.FromLTRB(vis.Left, vis.Top, vis.Right, vis.Bottom)
                        : Rectangle.Empty;

                    int frameInset = 7;
                    try
                    {
                        int sysFrame = GetSystemMetrics(SM_CXSIZEFRAME) + GetSystemMetrics(SM_CXPADDEDBORDER) - 1;
                        if (sysFrame >= 0 && sysFrame <= 16) frameInset = sysFrame;
                    }
                    catch { }

                    state.VisibleBounds = ResolveConsistentVisibleBounds(
                        state.RawBounds, dwmRect, hr == 0, state.Maximized, state.WorkArea, frameInset);
                    int wndStyle = GetWindowStyle(found);
                    bool isBorderless = ((wndStyle & WS_CAPTION) != WS_CAPTION) || ((wndStyle & WS_THICKFRAME) == 0);
                    state.TrueFullscreen = IsTrueFullscreen(state.RawBounds, state.MonitorBounds, state.WorkArea, isBorderless);
                }
            }
            catch { }
            return state;
        }

        /// <summary>
        /// 统一多屏异构 DPI 下的可见边界坐标系（纯逻辑，支持单元测试）：
        ///   · DwmGetWindowAttribute 始终返回物理像素，在扩展屏 DPI 与主屏不同时会偏离 GetWindowRect 的逻辑坐标系；
        ///   · 若 DWM 矩形与 RawBounds 四边差值均 ≤ 24px（同 DPI 屏幕），直接使用精确 DWM 矩形；
        ///   · 否则说明处于异构 DPI 扩展屏，直接基于同坐标系的 RawBounds 扣除标准阴影边距，保证 0px 精准贴靠。
        /// </summary>
        public static Rectangle ResolveConsistentVisibleBounds(Rectangle rawBounds, Rectangle dwmBounds,
            bool dwmOk, bool maximized, Rectangle workArea, int fallbackFrameInset)
        {
            if (maximized && workArea.Width > 0 && workArea.Height > 0)
                return workArea;

            if (dwmOk && dwmBounds.Width > 0 && dwmBounds.Height > 0 && rawBounds.Width > 0 && rawBounds.Height > 0)
            {
                bool sameSpace =
                    Math.Abs(dwmBounds.Left - rawBounds.Left) <= 24 &&
                    Math.Abs(dwmBounds.Right - rawBounds.Right) <= 24 &&
                    Math.Abs(dwmBounds.Top - rawBounds.Top) <= 24 &&
                    Math.Abs(dwmBounds.Bottom - rawBounds.Bottom) <= 24;
                if (sameSpace)
                    return dwmBounds;
            }

            if (rawBounds.Width <= fallbackFrameInset * 2 + 100 || rawBounds.Height <= fallbackFrameInset + 100)
                return rawBounds;

            int inset = Math.Max(0, Math.Min(16, fallbackFrameInset));
            return Rectangle.FromLTRB(
                rawBounds.Left + inset,
                rawBounds.Top,
                rawBounds.Right - inset,
                rawBounds.Bottom - inset);
        }

        /// <summary>
        /// 设置 NoteRAG 的 Win32 Owner 为 OneNote：
        ///   · 始终保持在 OneNote 上层（点 OneNote 笔记时侧边栏不会被盖住）
        ///   · 切换到浏览器等其他软件时，随 OneNote 一起退到后台（不霸屏）
        /// </summary>
        public static void SetOwner(IntPtr childHwnd, IntPtr ownerHwnd)
        {
            if (childHwnd == IntPtr.Zero) return;
            try
            {
                if (IntPtr.Size == 8) SetWindowLongPtr64(childHwnd, GWL_HWNDPARENT, ownerHwnd);
                else SetWindowLong32(childHwnd, GWL_HWNDPARENT, ownerHwnd);
            }
            catch { }
        }

        public class SavedOneNoteLayout
        {
            public IntPtr Handle;
            public uint ProcessId;
            public bool WasMaximized;
            public Rectangle OriginalRawBounds;
            public bool Adjusted;
        }

        public static bool IsTrueFullscreen(Rectangle rawBounds, Rectangle monitorBounds, Rectangle workArea)
        {
            return IsTrueFullscreen(rawBounds, monitorBounds, workArea, false);
        }

        public static bool IsTrueFullscreen(Rectangle rawBounds, Rectangle monitorBounds, Rectangle workArea, bool isBorderlessWindow)
        {
            if (rawBounds.Width <= 0 || rawBounds.Height <= 0 ||
                monitorBounds.Width <= 0 || monitorBounds.Height <= 0 ||
                workArea.Width <= 0 || workArea.Height <= 0)
                return false;

            bool coversMonitor = rawBounds.Left <= monitorBounds.Left + 2 &&
                                 rawBounds.Top <= monitorBounds.Top + 2 &&
                                 rawBounds.Right >= monitorBounds.Right - 2 &&
                                 rawBounds.Bottom >= monitorBounds.Bottom - 2;
            if (!coversMonitor) return false;

            bool hasTaskbarInset = (monitorBounds.Width - workArea.Width >= 16) ||
                                   (monitorBounds.Height - workArea.Height >= 16);
            return hasTaskbarInset || isBorderlessWindow;
        }

        public static Rectangle ComputeReservedOneNoteVisibleBounds(
            Rectangle workArea,
            Rectangle currentVisibleBounds,
            bool maximized,
            int sidebarWidth,
            DockSide side,
            out bool needsAdjust)
        {
            needsAdjust = false;
            if (workArea.Width <= 0 || workArea.Height <= 0 || sidebarWidth <= 0)
                return currentVisibleBounds;
            if (workArea.Width - sidebarWidth < 420)
                return currentVisibleBounds;

            if (maximized)
            {
                int targetW = workArea.Width - sidebarWidth;
                int targetX = side == DockSide.Left ? (workArea.Left + sidebarWidth) : workArea.Left;
                needsAdjust = true;
                return new Rectangle(targetX, workArea.Top, targetW, workArea.Height);
            }

            if (currentVisibleBounds.Width <= 0 || currentVisibleBounds.Height <= 0)
                return currentVisibleBounds;

            int minOneNoteW = Math.Min(640, Math.Max(420, workArea.Width / 2));
            if (side == DockSide.Left)
            {
                int spaceLeft = currentVisibleBounds.Left - workArea.Left;
                if (spaceLeft >= sidebarWidth - 2)
                    return currentVisibleBounds;

                int desiredLeft = workArea.Left + sidebarWidth;
                if (currentVisibleBounds.Right - desiredLeft >= minOneNoteW)
                {
                    needsAdjust = true;
                    return new Rectangle(desiredLeft, currentVisibleBounds.Top, currentVisibleBounds.Right - desiredLeft, currentVisibleBounds.Height);
                }

                int newRight = Math.Min(workArea.Right, desiredLeft + minOneNoteW);
                if (newRight - desiredLeft < 420) return currentVisibleBounds;
                needsAdjust = true;
                return new Rectangle(desiredLeft, currentVisibleBounds.Top, newRight - desiredLeft, currentVisibleBounds.Height);
            }

            int spaceRight = workArea.Right - currentVisibleBounds.Right;
            if (spaceRight >= sidebarWidth - 2)
                return currentVisibleBounds;

            int desiredRight = workArea.Right - sidebarWidth;
            if (desiredRight - currentVisibleBounds.Left >= minOneNoteW)
            {
                needsAdjust = true;
                return new Rectangle(currentVisibleBounds.Left, currentVisibleBounds.Top, desiredRight - currentVisibleBounds.Left, currentVisibleBounds.Height);
            }

            int newLeft = Math.Max(workArea.Left, desiredRight - minOneNoteW);
            if (desiredRight - newLeft < 420) return currentVisibleBounds;
            needsAdjust = true;
            return new Rectangle(newLeft, currentVisibleBounds.Top, desiredRight - newLeft, currentVisibleBounds.Height);
        }

        /// <summary>
        /// 让 OneNote 主动贴合 NoteRAG：
        ///   · 即使 OneNote 当前处于最大化，也自动还原并把 OneNote 铺满剩余工作区（兼容右侧与左侧贴靠），
        ///     做到 0 像素无缝并排且完全不遮挡 OneNote 任何按钮或笔记正文；
        ///   · 自动跳过覆盖任务栏的 F11 无边框真全屏；
        ///   · 记录 OneNote 原始状态，关闭、最小化或解除吸附时自动还原回最大化/原尺寸。
        /// </summary>
        public static bool TryMakeRoomNextToOneNote(OneNoteWindowState on, int sidebarWidth, ref SavedOneNoteLayout saved)
        {
            return TryMakeRoomNextToOneNote(on, sidebarWidth, DockSide.Right, ref saved);
        }

        public static bool TryMakeRoomNextToOneNote(OneNoteWindowState on, int sidebarWidth, DockSide side, ref SavedOneNoteLayout saved)
        {
            if (on == null || !on.Found || on.Minimized || on.TrueFullscreen) return false;

            bool needsAdjust;
            Rectangle targetVis = ComputeReservedOneNoteVisibleBounds(
                on.WorkArea, on.VisibleBounds, on.Maximized, sidebarWidth, side, out needsAdjust);
            if (!needsAdjust) return false;

            bool sameWindow = saved != null && saved.Adjusted && saved.Handle == on.Handle &&
                              (saved.ProcessId == 0 || on.ProcessId == 0 || saved.ProcessId == on.ProcessId);

            if (on.Maximized)
            {
                if (!sameWindow)
                {
                    saved = new SavedOneNoteLayout { Handle = on.Handle, ProcessId = on.ProcessId, WasMaximized = true, OriginalRawBounds = on.RawBounds, Adjusted = true };
                }
                ShowWindow(on.Handle, SW_RESTORE);
                OneNoteWindowState restored = QueryOneNoteWindow();
                if (!restored.Found) return false;
                int lShadow = Math.Max(0, Math.Min(24, restored.VisibleBounds.Left - restored.RawBounds.Left));
                int rShadow = Math.Max(0, Math.Min(24, restored.RawBounds.Right - restored.VisibleBounds.Right));
                int tShadow = Math.Max(0, Math.Min(24, restored.VisibleBounds.Top - restored.RawBounds.Top));
                int bShadow = Math.Max(0, Math.Min(24, restored.RawBounds.Bottom - restored.VisibleBounds.Bottom));
                SetWindowPos(on.Handle, IntPtr.Zero,
                    targetVis.Left - lShadow,
                    targetVis.Top - tShadow,
                    targetVis.Width + lShadow + rShadow,
                    targetVis.Height + tShadow + bShadow,
                    SWP_NOZORDER | SWP_NOACTIVATE);
                return true;
            }

            if (!sameWindow)
            {
                saved = new SavedOneNoteLayout { Handle = on.Handle, ProcessId = on.ProcessId, WasMaximized = false, OriginalRawBounds = on.RawBounds, Adjusted = true };
            }

            int leftShadow = Math.Max(0, Math.Min(24, on.VisibleBounds.Left - on.RawBounds.Left));
            int rightShadow = Math.Max(0, Math.Min(24, on.RawBounds.Right - on.VisibleBounds.Right));
            SetWindowPos(on.Handle, IntPtr.Zero,
                targetVis.Left - leftShadow,
                on.RawBounds.Top,
                targetVis.Width + leftShadow + rightShadow,
                on.RawBounds.Height,
                SWP_NOZORDER | SWP_NOACTIVATE);
            return true;
        }

        /// <summary>关闭 NoteRAG 或解除吸附时，把 OneNote 恢复到之前的最大化/原窗口尺寸。</summary>
        public static void RestoreOneNoteLayout(ref SavedOneNoteLayout saved)
        {
            if (saved == null || !saved.Adjusted || saved.Handle == IntPtr.Zero) return;
            try
            {
                if (IsWindow(saved.Handle) && !IsIconic(saved.Handle))
                {
                    if (saved.ProcessId != 0)
                    {
                        uint curPid = 0;
                        GetWindowThreadProcessId(saved.Handle, out curPid);
                        if (curPid != saved.ProcessId)
                        {
                            saved = null;
                            return;
                        }
                    }
                    if (saved.WasMaximized)
                        ShowWindow(saved.Handle, SW_MAXIMIZE);
                    else if (saved.OriginalRawBounds.Width > 200 && saved.OriginalRawBounds.Height > 200)
                        SetWindowPos(saved.Handle, IntPtr.Zero, saved.OriginalRawBounds.Left, saved.OriginalRawBounds.Top,
                            saved.OriginalRawBounds.Width, saved.OriginalRawBounds.Height, SWP_NOZORDER | SWP_NOACTIVATE);
                }
            }
            catch { }
            saved = null;
        }

        /// <summary>
        /// 磁吸靠近检测（纯逻辑，支持单元测试）：
        /// 当 NoteRAG 窗体与 OneNote 窗体纵向有交集，且左/右边缘间距 ≤ thresholdPx 时触发自动磁吸。
        /// </summary>
        public static bool TryDetectMagneticSnap(Rectangle panelBounds, Rectangle oneNoteVisibleBounds,
            int thresholdPx, out DockSide snapSide)
        {
            snapSide = DockSide.Right;
            if (panelBounds.Width <= 0 || panelBounds.Height <= 0 ||
                oneNoteVisibleBounds.Width <= 0 || oneNoteVisibleBounds.Height <= 0)
                return false;

            int t = Math.Max(16, thresholdPx);
            bool verticalNear = panelBounds.Bottom > oneNoteVisibleBounds.Top - t &&
                                panelBounds.Top < oneNoteVisibleBounds.Bottom + t;
            if (!verticalNear) return false;

            int distRight = Math.Abs(panelBounds.Left - oneNoteVisibleBounds.Right);
            int distInnerRight = Math.Abs(panelBounds.Right - oneNoteVisibleBounds.Right);
            int distLeft = Math.Abs(panelBounds.Right - oneNoteVisibleBounds.Left);

            if (distRight <= t || distInnerRight <= t)
            {
                snapSide = DockSide.Right;
                return true;
            }
            if (distLeft <= t)
            {
                snapSide = DockSide.Left;
                return true;
            }
            return false;
        }

        /// <summary>计算 0 像素无缝贴边矩形（兼容原有 5 参数签名，默认贴右侧）。</summary>
        public static Rectangle ComputeDockedBounds(bool oneNoteFound, Rectangle oneNoteVisibleBounds,
            bool oneNoteMaximized, Rectangle workArea, int desiredWidth)
        {
            return ComputeDockedBounds(oneNoteFound, oneNoteVisibleBounds, oneNoteMaximized, workArea, desiredWidth, DockSide.Right);
        }

        /// <summary>
        /// 计算 0 像素无缝贴边矩形（支持贴 OneNote 右侧或左侧，全面兼容多屏异构 DPI）：
        ///   1. OneNote 非最大化且目标侧放得下 → 0px 紧贴 OneNote 可见边界，高度与 OneNote 对齐；
        ///   2. 目标侧放不下或 OneNote 最大化 → 紧贴对应侧内边缘（绝不跨屏飞走或留桌面壁纸缝隙）；
        ///   3. OneNote 未运行 → 贴当前工作区右侧停靠。
        /// </summary>
        public static Rectangle ComputeDockedBounds(bool oneNoteFound, Rectangle oneNoteVisibleBounds,
            bool oneNoteMaximized, Rectangle workArea, int desiredWidth, DockSide side)
        {
            int w = Math.Max(340, Math.Min(desiredWidth, workArea.Width - 40));

            if (!oneNoteFound || oneNoteVisibleBounds.Width <= 0 || oneNoteVisibleBounds.Height <= 0)
            {
                int h = Math.Max(480, workArea.Height - 24);
                int top = workArea.Top + (workArea.Height - h) / 2;
                return new Rectangle(workArea.Right - w, top, w, h);
            }

            if (oneNoteMaximized)
            {
                int x = side == DockSide.Left ? workArea.Left : (workArea.Right - w);
                return new Rectangle(x, workArea.Top, w, workArea.Height);
            }

            int topY = Math.Max(workArea.Top, oneNoteVisibleBounds.Top);
            int height = Math.Min(workArea.Bottom - topY, Math.Max(480, oneNoteVisibleBounds.Height));

            if (side == DockSide.Left)
            {
                int spaceLeft = oneNoteVisibleBounds.Left - workArea.Left;
                if (spaceLeft >= w)
                    return new Rectangle(oneNoteVisibleBounds.Left - w, topY, w, height);
                int innerLeftEdge = Math.Min(workArea.Right - w, Math.Max(workArea.Left, oneNoteVisibleBounds.Left));
                return new Rectangle(innerLeftEdge, topY, w, height);
            }

            int spaceRight = workArea.Right - oneNoteVisibleBounds.Right;
            if (spaceRight >= w)
            {
                // 0px 紧贴 OneNote 可见右边缘，彻底无壁纸缝隙
                return new Rectangle(oneNoteVisibleBounds.Right, topY, w, height);
            }

            // 右侧放不下时，紧贴 OneNote 可见右边缘内侧，绝不跳到屏幕最右留出中间壁纸缝
            int innerRightEdge = Math.Max(workArea.Left, oneNoteVisibleBounds.Right - w);
            return new Rectangle(innerRightEdge, topY, w, height);
        }
    }
}
