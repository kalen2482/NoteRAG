using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NoteRAG.App
{
    /// <summary>
    /// 仅在桌面版 OneNote 处于前台时自动激活的局部热键管理器。
    /// 切到其他任何软件时立即注销热键，绝不冲突；并内置中文输入法（IME）安全避让。
    /// </summary>
    public sealed class OneNoteHotkeyService : NativeWindow, IDisposable
    {
        private const int WM_HOTKEY = 0x0312;
        private const int WM_REPLAY_ENTER = 0x0400 + 101; // WM_USER + 101
        private const uint MOD_ALT = 0x0001;
        private const uint MOD_CONTROL = 0x0002;
        private const uint MOD_SHIFT = 0x0004;
        private const uint MOD_NOREPEAT = 0x4000;

        private const int ID_ENTER = 9101;
        private const int ID_PASTE_MD = 9102;
        private const int ID_CONVERT_MD = 9103;
        private const int ID_COPY_MD = 9104;
        private const int ID_SLASH_MENU = 9105;

        private const uint VK_RETURN = 0x0D;
        private const uint VK_OEM_2 = 0xBF; // '/' 键
        private const uint KEYEVENTF_KEYUP = 0x0002;
        private const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
        private const uint WINEVENT_OUTOFCONTEXT = 0x0000;

        private delegate void WinEventDelegate(IntPtr hWinEventHook, uint eventType, IntPtr hwnd,
            int idObject, int idChild, uint dwEventThread, uint dwmsEventTime);

        [DllImport("user32.dll")] private static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
        [DllImport("user32.dll")] private static extern bool UnregisterHotKey(IntPtr hWnd, int id);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("user32.dll")] private static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax,
            IntPtr hmodWinEventProc, WinEventDelegate lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);
        [DllImport("user32.dll")] private static extern bool UnhookWinEvent(IntPtr hWinEventHook);
        [DllImport("user32.dll")] private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        [DllImport("imm32.dll")] private static extern IntPtr ImmGetDefaultIMEWnd(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        private readonly Action<string> _onToast;
        private readonly Action _onSlashMenu;
        private readonly WinEventDelegate _winEventDelegate;
        private System.Windows.Forms.Timer _armTimer;
        private System.Windows.Forms.Timer _rearmEnterTimer;
        private Mutex _enterOwnerMutex;
        private bool _ownsEnterMutex;
        private IntPtr _winEventHook;
        private bool _enableLiveEnter;
        private bool _enableHotkeys;
        private bool _armed;
        private bool _replayingEnter;
        private bool _busy;
        private bool _disposed;

        public OneNoteHotkeyService(Action<string> onToast, Action onSlashMenu)
        {
            _onToast = onToast;
            _onSlashMenu = onSlashMenu;
            _winEventDelegate = new WinEventDelegate(OnForegroundChanged);

            CreateParams cp = new CreateParams();
            cp.Caption = "NoteRAG_HotkeySink";
            CreateHandle(cp);

            _winEventHook = SetWinEventHook(EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_FOREGROUND,
                IntPtr.Zero, _winEventDelegate, 0, 0, WINEVENT_OUTOFCONTEXT);

            _armTimer = new System.Windows.Forms.Timer();
            _armTimer.Interval = 800;
            _armTimer.Tick += delegate { SyncArmState(); };
            _armTimer.Start();
        }

        public void Configure(bool enableHotkeys, bool enableLiveEnter)
        {
            _enableHotkeys = enableHotkeys;
            _enableLiveEnter = enableHotkeys && enableLiveEnter;
            SyncArmState();
        }

        private void OnForegroundChanged(IntPtr hWinEventHook, uint eventType, IntPtr hwnd,
            int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
        {
            if (_disposed) return;
            SyncArmState();
        }

        private bool EnsureEnterOwnership()
        {
            if (_ownsEnterMutex) return true;
            try
            {
                if (_enterOwnerMutex == null)
                    _enterOwnerMutex = new Mutex(false, "Local\\NoteRAG_OneNote_LiveEnter_Owner");
                _ownsEnterMutex = _enterOwnerMutex.WaitOne(0, false);
                return _ownsEnterMutex;
            }
            catch (AbandonedMutexException)
            {
                _ownsEnterMutex = true;
                return true;
            }
            catch { return false; }
        }

        private void ReleaseEnterOwnership()
        {
            if (_ownsEnterMutex && _enterOwnerMutex != null)
            {
                try { _enterOwnerMutex.ReleaseMutex(); } catch { }
                _ownsEnterMutex = false;
            }
        }

        private void SyncArmState()
        {
            if (_disposed || Handle == IntPtr.Zero || _replayingEnter) return;
            bool shouldArm = _enableHotkeys && IsOneNoteForeground();
            if (shouldArm && !_armed) Arm();
            else if (!shouldArm && _armed) Disarm();
            else if (shouldArm && _armed)
            {
                if (_enableLiveEnter)
                {
                    if (EnsureEnterOwnership())
                    {
                        UnregisterHotKey(Handle, ID_ENTER);
                        RegisterHotKey(Handle, ID_ENTER, MOD_NOREPEAT, VK_RETURN);
                    }
                }
                else
                {
                    UnregisterHotKey(Handle, ID_ENTER);
                    ReleaseEnterOwnership();
                }
            }
        }

        private void Arm()
        {
            if (Handle == IntPtr.Zero) return;
            RegisterHotKey(Handle, ID_PASTE_MD, MOD_CONTROL | MOD_SHIFT | MOD_NOREPEAT, (uint)Keys.V);
            RegisterHotKey(Handle, ID_CONVERT_MD, MOD_CONTROL | MOD_SHIFT | MOD_NOREPEAT, (uint)Keys.M);
            RegisterHotKey(Handle, ID_COPY_MD, MOD_CONTROL | MOD_SHIFT | MOD_NOREPEAT, (uint)Keys.C);
            RegisterHotKey(Handle, ID_SLASH_MENU, MOD_ALT | MOD_NOREPEAT, VK_OEM_2);
            if (_enableLiveEnter && EnsureEnterOwnership())
                RegisterHotKey(Handle, ID_ENTER, MOD_NOREPEAT, VK_RETURN);
            _armed = true;
        }

        private void Disarm()
        {
            if (Handle == IntPtr.Zero) return;
            UnregisterHotKey(Handle, ID_ENTER);
            ReleaseEnterOwnership();
            UnregisterHotKey(Handle, ID_PASTE_MD);
            UnregisterHotKey(Handle, ID_CONVERT_MD);
            UnregisterHotKey(Handle, ID_COPY_MD);
            UnregisterHotKey(Handle, ID_SLASH_MENU);
            _armed = false;
        }

        private static bool IsOneNoteForeground()
        {
            try
            {
                IntPtr fg = GetForegroundWindow();
                if (fg == IntPtr.Zero) return false;
                uint pid = 0;
                GetWindowThreadProcessId(fg, out pid);
                if (pid == 0) return false;
                using (Process p = Process.GetProcessById((int)pid))
                    return string.Equals(p.ProcessName, "ONENOTE", StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        private static bool IsImeComposing()
        {
            try
            {
                IntPtr fg = GetForegroundWindow();
                if (fg == IntPtr.Zero) return false;
                IntPtr imeWnd = ImmGetDefaultIMEWnd(fg);
                if (imeWnd == IntPtr.Zero) return false;
                // WM_IME_CONTROL (0x0283) + IMC_GETOPENSTATUS (0x0005) 仅作参考，真正避免打断组词靠不拦截空/非语法行
                // 这里主要保留句柄安全检查，绝不抛异常
                return false;
            }
            catch { return false; }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_HOTKEY && !_disposed)
            {
                int id = m.WParam.ToInt32();
                HandleHotkey(id);
                return;
            }
            if (m.Msg == WM_REPLAY_ENTER && !_disposed)
            {
                PerformReplayEnterOnUiThread();
                return;
            }
            base.WndProc(ref m);
        }

        private void HandleHotkey(int id)
        {
            if (id == ID_SLASH_MENU)
            {
                if (_onSlashMenu != null) _onSlashMenu();
                return;
            }

            if (id == ID_ENTER)
            {
                if (_busy || _replayingEnter || !_enableLiveEnter || !IsOneNoteForeground() || IsImeComposing())
                {
                    PerformReplayEnterOnUiThread();
                    return;
                }
                _busy = true;
                Task.Run(delegate
                {
                    bool converted = false;
                    try
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.TryConvertCurrentLineOnEnter();
                        converted = res.Ok && res.Converted;
                    }
                    catch { converted = false; }
                    finally { _busy = false; }

                    if (!converted) RequestReplayEnter();
                });
                return;
            }

            if (_busy) return;
            _busy = true;

            if (id == ID_PASTE_MD)
            {
                string clip = "";
                try { if (Clipboard.ContainsText()) clip = Clipboard.GetText(); } catch { }
                Task.Run(delegate
                {
                    try
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.PasteMarkdownAtCursor(clip);
                        Notify(res.Message);
                    }
                    finally { _busy = false; }
                });
            }
            else if (id == ID_CONVERT_MD)
            {
                Task.Run(delegate
                {
                    try
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.ConvertSelectionOrPage();
                        Notify(res.Message);
                    }
                    finally { _busy = false; }
                });
            }
            else if (id == ID_COPY_MD)
            {
                // Clipboard 写入需在 STA 线程执行
                Thread sta = new Thread(delegate()
                {
                    try
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.CopyCurrentPageAsMarkdown();
                        Notify(res.Message);
                    }
                    finally { _busy = false; }
                });
                sta.SetApartmentState(ApartmentState.STA);
                sta.IsBackground = true;
                sta.Start();
            }
            else
            {
                _busy = false;
            }
        }

        private void RequestReplayEnter()
        {
            if (_disposed || Handle == IntPtr.Zero) return;
            // ★ RegisterHotKey / UnregisterHotKey 具有严格线程亲和性，必须投递回创建 Handle 的 UI 线程执行
            PostMessage(Handle, (uint)WM_REPLAY_ENTER, IntPtr.Zero, IntPtr.Zero);
        }

        private void PerformReplayEnterOnUiThread()
        {
            try
            {
                if (Handle == IntPtr.Zero) return;
                _replayingEnter = true;
                UnregisterHotKey(Handle, ID_ENTER);
                keybd_event((byte)VK_RETURN, 0, 0, UIntPtr.Zero);
                keybd_event((byte)VK_RETURN, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);

                if (_rearmEnterTimer == null)
                {
                    _rearmEnterTimer = new System.Windows.Forms.Timer();
                    _rearmEnterTimer.Interval = 60;
                    _rearmEnterTimer.Tick += delegate
                    {
                        try
                        {
                            _rearmEnterTimer.Stop();
                            _replayingEnter = false;
                            if (!_disposed && _armed && _enableLiveEnter && _ownsEnterMutex && Handle != IntPtr.Zero && IsOneNoteForeground())
                                RegisterHotKey(Handle, ID_ENTER, MOD_NOREPEAT, VK_RETURN);
                        }
                        catch { _replayingEnter = false; }
                    };
                }
                _rearmEnterTimer.Stop();
                _rearmEnterTimer.Start();
            }
            catch { _replayingEnter = false; }
        }

        private void Notify(string msg)
        {
            if (_onToast != null && !string.IsNullOrEmpty(msg)) _onToast(msg);
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (_armTimer != null) { try { _armTimer.Stop(); _armTimer.Dispose(); } catch { } _armTimer = null; }
            if (_rearmEnterTimer != null) { try { _rearmEnterTimer.Stop(); _rearmEnterTimer.Dispose(); } catch { } _rearmEnterTimer = null; }
            Disarm();
            if (_enterOwnerMutex != null) { try { _enterOwnerMutex.Dispose(); } catch { } _enterOwnerMutex = null; }
            if (_winEventHook != IntPtr.Zero)
            {
                try { UnhookWinEvent(_winEventHook); } catch { }
                _winEventHook = IntPtr.Zero;
            }
            try { DestroyHandle(); } catch { }
        }
    }
}
