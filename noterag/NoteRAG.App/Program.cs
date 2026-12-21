using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NoteRAG.App
{
    // 少量 Win32 互操作：注册/投递“激活面板”消息，实现单实例唤起
    internal static class Native
    {
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        public static extern uint RegisterWindowMessage(string lpString);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool AllowSetForegroundWindow(uint processId);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern bool AttachThreadInput(uint threadId, uint attachToThreadId, bool attach);

        [DllImport("user32.dll")]
        private static extern bool ShowWindowAsync(IntPtr hWnd, int command);

        [DllImport("user32.dll")]
        private static extern bool BringWindowToTop(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr SetActiveWindow(IntPtr hWnd);

        private const int SW_RESTORE = 9;

        public static readonly IntPtr HWND_BROADCAST = new IntPtr(0xFFFF);
        public const string ActivateMessageName = "NoteRAG.ActivatePanel.Message";

        private static uint _activate = 0;

        // RegisterWindowMessage 对同一字符串在系统范围内返回同一消息号
        public static uint EnsureActivateMessage()
        {
            if (_activate == 0) _activate = RegisterWindowMessage(ActivateMessageName);
            return _activate;
        }

        /// <summary>Restore and promote the main panel after an explicit user action.</summary>
        public static bool PromoteWindow(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero) return false;
            ShowWindowAsync(hWnd, SW_RESTORE);

            uint ignoredPid;
            IntPtr foreground = GetForegroundWindow();
            uint foregroundThread = foreground == IntPtr.Zero ? 0 : GetWindowThreadProcessId(foreground, out ignoredPid);
            uint targetThread = GetWindowThreadProcessId(hWnd, out ignoredPid);
            uint currentThread = GetCurrentThreadId();
            bool attached = false;
            bool attachedTarget = false;
            try
            {
                // The Ribbon callback runs in OneNote's COM surrogate. Temporarily sharing its
                // foreground input queue lets this user-initiated activation pass Windows' focus lock.
                if (foregroundThread != 0 && foregroundThread != currentThread)
                    attached = AttachThreadInput(currentThread, foregroundThread, true);
                if (targetThread != 0 && targetThread != currentThread && targetThread != foregroundThread)
                    attachedTarget = AttachThreadInput(currentThread, targetThread, true);

                BringWindowToTop(hWnd);
                SetForegroundWindow(hWnd);
                SetActiveWindow(hWnd);
                return GetForegroundWindow() == hWnd;
            }
            finally
            {
                if (attached) AttachThreadInput(currentThread, foregroundThread, false);
                if (attachedTarget)
                    AttachThreadInput(currentThread, targetThread, false);
            }
        }
    }

    /// <summary>
    /// DPI 感知声明（v0.5.10）。
    ///
    /// 不声明会怎样：Windows 把整张 900x620 的画面**位图放大 1.5 倍**再贴屏，
    /// 文字/图标/边线/圆角一起发虚。**这不是字体问题** —— 实测把物理分辨率与
    /// 未感知进程看到的"虚拟分辨率"一除就是 1.5002，用户截图宽度 ÷ 窗口逻辑宽度也恒为 1.50。
    ///
    /// 三条"便宜路子"都实测排除过（对照截图逐像素一致，毫无改善），**不要再试**：
    ///   1) 运行期 SetProcessDpiAwarenessContext(UNAWARE_GDISCALED / -5)（API 返回 True 也没效果）
    ///   2) 同上只是换个调用位置（构建开关）
    ///   3) 官方兼容性开关 HKCU\...\AppCompatFlags\Layers = "~ GDIDPISCALING DPIUNAWARE"（"系统(增强)"）
    /// 原因：WinForms 连 Label/TextBox 这类标准控件都是**先画进内存位图再贴屏**，
    /// 而 GDI 缩放只作用于"直接画到窗口 DC"的文字，被内存位图这一层挡掉了。
    ///
    /// 所以只有一条路：**声明感知 + 自己按比例画**（几何常量全过 Theme.S）。
    /// 这里选"系统 DPI 感知"（SYSTEM_AWARE）而不是每显示器（PER_MONITOR_V2）：
    /// 后者要求程序响应 WM_DPICHANGED 并重建字体、重跑全部布局，而本程序的字体是静态只读的，
    /// 改造面过大；系统感知在主显示器上完全正确，拖到别的显示器时退回老办法（略虚但不错位）。
    /// </summary>
    internal static class Dpi
    {
        private const int LOGPIXELSX = 88;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr hdc, int index);

        /// <summary>必须在创建任何窗口之前调用，且必须在建界面之前把 Theme.Scale 定下来。</summary>
        public static void Initialize()
        {
            try
            {
                // -2 = DPI_AWARENESS_CONTEXT_SYSTEM_AWARE
                if (!SetProcessDpiAwarenessContext(new IntPtr(-2)))
                {
                    try { SetProcessDPIAware(); } catch { }   // 老系统兜底（Vista+）
                }
            }
            catch
            {
                try { SetProcessDPIAware(); } catch { }
            }
            Theme.Scale = ReadScale();
        }

        /// <summary>
        /// 读系统缩放比例。注意必须**在声明感知之后**读 —— 未声明感知的进程拿到的屏幕 DC
        /// 是虚拟化的（恒为 96），那个值不可信。
        /// </summary>
        private static float ReadScale()
        {
            try
            {
                IntPtr hdc = GetDC(IntPtr.Zero);
                if (hdc == IntPtr.Zero) return 1f;
                int dpi = GetDeviceCaps(hdc, LOGPIXELSX);
                ReleaseDC(IntPtr.Zero, hdc);
                float s = dpi / 96f;
                // 兜底：异常取值一律当 100%，绝不因为读不到 DPI 就把界面搞崩
                if (s < 0.5f || s > 4f) return 1f;
                return s;
            }
            catch { return 1f; }
        }
    }

    static class Program
    {
        /// <summary>
        /// 去掉"只差大小写"的重复环境变量名（v0.5.10 修）。
        ///
        /// 为什么必须做：ProcessStartInfo.EnvironmentVariables 在**第一次被访问**时，会把当前进程的
        /// 环境变量逐条塞进一个不区分大小写的字典；一旦环境块里同时存在 HTTP_PROXY 与 http_proxy
        /// 这种"同名不同大小写"的条目，塞第二条就抛 ArgumentException：
        ///     已添加项。字典中的关键字:“HTTP_PROXY”所添加的关键字:“http_proxy”
        ///
        /// 后果不是"少注入几个变量"，而是**注入动作整体失败** —— 引擎一个环境变量都拿不到
        /// （DB_PATH / JWT_SECRET / 模型密钥全丢），「启动引擎」永久失败，而用户看到的只是
        /// 一句看不懂的字典报错。装过代理工具的机器（Clash、v2ray、Git Bash、WSL 互操作等）
        /// 很容易同时存在两种写法。
        ///
        /// 做法：同一组（忽略大小写）只留一个名字，其余删掉。**值不会丢** —— Windows 查环境变量
        /// 本来就不区分大小写，删掉 http_proxy 之后，谁问 http_proxy 都仍然拿到 HTTP_PROXY 的值
        /// （已实测：去重后子进程里 http_proxy/https_proxy 照旧可见、值不变）。
        ///
        /// 必须尽早调用：ProcessStartInfo 一旦被用过就晚了。
        /// </summary>
        private static void NormalizeEnvironment()
        {
            try
            {
                Dictionary<string, string> seen = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                List<string> dups = new List<string>();
                foreach (DictionaryEntry e in Environment.GetEnvironmentVariables())
                {
                    string k = e.Key as string;
                    if (string.IsNullOrEmpty(k)) continue;
                    if (seen.ContainsKey(k)) dups.Add(k);
                    else seen[k] = e.Value as string;
                }
                for (int i = 0; i < dups.Count; i++)
                {
                    try { Environment.SetEnvironmentVariable(dups[i], null); } catch { }
                }
            }
            catch { }
        }

        [STAThread]
        static void Main(string[] args)
        {
            // 必须在最早的 HTTPS 请求之前设置：只装 .NET 4.5~4.6.2 的机器默认只协商 TLS 1.0，
            // 会让 DeepSeek 等服务的"测试连接"直接报"地址无法访问"，把用户引向网络排查。
            try { System.Net.ServicePointManager.SecurityProtocol = (System.Net.SecurityProtocolType)3072; }
            catch { }

            // 全局异常兜底：没有它，任何 UI 事件里的未捕获异常都会变成 .NET 默认"继续/退出"框，
            // 用户视角就是崩溃，而且没有任何本地日志可供远程排障。
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += delegate(object s, System.Threading.ThreadExceptionEventArgs e)
            {
                ReportCrash("UI", e.Exception);
            };
            AppDomain.CurrentDomain.UnhandledException += delegate(object s, UnhandledExceptionEventArgs e)
            {
                ReportCrash("AppDomain", e.ExceptionObject as Exception);
            };
            TaskScheduler.UnobservedTaskException += delegate(object s, UnobservedTaskExceptionEventArgs e)
            {
                ReportCrash("Task", e.Exception);
                e.SetObserved();
            };

            // 必须最早调用：一旦创建过窗口，系统就会拒绝改 DPI 感知档；
            // 而且界面里所有尺寸都要用 Theme.Scale 换算，所以它必须在此之前定好
            Dpi.Initialize();

            // 尽早清理"大小写重复"的环境变量名，否则后面启动引擎时环境注入会整体失败
            NormalizeEnvironment();

            // 解析命令行参数：Ribbon 各功能组靠它定位对应面板视图或执行 AI 任务
            string page = "chat";
            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i].ToLower();
                if (a == "--index") page = "kb";
                else if (a == "--settings") page = "settings";
                else if (a == "--tools") page = "tools";
                else if (a == "--ai-task") page = "ai_task";
                else if (a == "--commands") page = "chat";
            }

            // 单实例：已运行则激活已有窗口而非再开一个
            const string mutexName = "NoteRAG.App.SingleInstance.Mutex";
            bool createdNew = false;
            Mutex mutex = new Mutex(true, mutexName, out createdNew);
            if (!createdNew)
            {
                OneNoteBridge.LogNavTrace("Program.Main single-instance forward page=" + page + " code=" + PageCode(page));
                OneNoteBridge.WriteNavigationRequest(page);
                uint msg = Native.EnsureActivateMessage();
                Process current = Process.GetCurrentProcess();
                Process[] instances = Process.GetProcessesByName(current.ProcessName);
                try
                {
                    for (int i = 0; i < instances.Length; i++)
                    {
                        using (Process instance = instances[i])
                        {
                            try
                            {
                                if (instance.Id != current.Id && instance.MainWindowHandle != IntPtr.Zero)
                                {
                                    Native.AllowSetForegroundWindow((uint)instance.Id);
                                    bool directOk = Native.PostMessage(instance.MainWindowHandle, msg, (IntPtr)PageCode(page), IntPtr.Zero);
                                    OneNoteBridge.LogNavTrace("Program.Main direct PostMessage hwnd=" + instance.MainWindowHandle + " ok=" + directOk);
                                }
                            }
                            catch { }
                        }
                    }
                }
                finally { current.Dispose(); }

                bool bcastOk = Native.PostMessage(Native.HWND_BROADCAST, msg, (IntPtr)PageCode(page), IntPtr.Zero);
                OneNoteBridge.LogNavTrace("Program.Main broadcast PostMessage ok=" + bcastOk);
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm(page));
            GC.KeepAlive(mutex);
        }

        /// <summary>
        /// 把未处理异常写到 %LOCALAPPDATA%\NoteRAG\crash.log。
        /// 只在 UI 线程异常时弹一次提示（进程还活着，用户需要知道去哪看）；
        /// AppDomain/后台任务异常只落盘，避免对话框满天飞。
        /// </summary>
        private static void ReportCrash(string source, Exception ex)
        {
            string path = "";
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");
                Directory.CreateDirectory(dir);
                path = Path.Combine(dir, "crash.log");
                string text = "=== " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " [" + source + "] ===\r\n"
                            + (ex == null ? "(no exception object)" : ex.ToString()) + "\r\n\r\n";
                File.AppendAllText(path, text, Encoding.UTF8);
            }
            catch { }

            if (source != "UI") return;
            try
            {
                MessageBox.Show("NoteRAG 遇到一个未处理的错误，已记录到：\n" + path +
                                "\n\n" + (ex == null ? "" : ex.Message),
                    "NoteRAG", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch { }
        }

        // 页面名 -> 数值代码（跨进程消息投递用）
        public static int PageCode(string page)
        {
            if (page == "kb") return 1;
            if (page == "settings") return 2;
            if (page == "about") return 3;
            if (page == "tools") return 4;
            if (page == "ai_task") return 5;
            return 0;
        }

        // 数值代码 -> 页面名
        public static string PageFromCode(int code)
        {
            if (code == 1) return "kb";
            if (code == 2) return "settings";
            if (code == 3) return "about";
            if (code == 4) return "tools";
            if (code == 5) return "ai_task";
            return "chat";
        }
    }
}
