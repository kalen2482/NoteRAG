// QA 工具：向正在运行的 NoteRAG 主窗口输入框粘贴一段中文问题、回车发送，
// 等待回答完成后用 PrintWindow 抓一张 PNG。
//
// 用法: send_ask.exe <out.png> <waitSeconds> <question...>
// 例:   send_ask.exe D:\NoteRAG\tmp_qa_verify536\43-chat-real.png 25 Docker 部署踩过哪些坑
//
// 为什么要走剪贴板 + WM_PASTE：WM_CHAR 的 wParam 在多字节场景下会被按 ANSI 解释，
// 中文会变成 "Docker 鑻?)番..." 之类的乱码。走剪贴板绕开编码。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

internal static class SendAsk
{
    [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc cb, IntPtr p);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr h, EnumProc cb, IntPtr p);
    [DllImport("user32.dll")] private static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] private static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] private static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] private static extern uint RegisterWindowMessage(string name);
    [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] private static extern void mouse_event(uint flags, int dx, int dy, uint data, UIntPtr extra);

    private const uint WM_PASTE = 0x0302;
    private const uint WM_KEYDOWN = 0x0100;
    private const uint WM_KEYUP = 0x0101;
    private const uint WM_SETFOCUS = 0x0007;
    private const uint EM_SETSEL = 0x00B1;
    private const int SW_RESTORE = 9;
    private const int VK_RETURN = 0x0D;
    private const uint BM_CLICK = 0x00F5;
    private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
    private const uint MOUSEEVENTF_LEFTUP = 0x0004;
    private static readonly IntPtr HWND_BROADCAST = new IntPtr(0xFFFF);

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT { public int Left, Top, Right, Bottom; }

    private delegate bool EnumProc(IntPtr h, IntPtr p);

    private static List<IntPtr> _found = new List<IntPtr>();

    private static bool Collect(IntPtr h, IntPtr p) { _found.Add(h); return true; }

    private static string ClassOf(IntPtr h)
    {
        StringBuilder sb = new StringBuilder(256);
        GetClassName(h, sb, 256);
        return sb.ToString();
    }

    private static string TitleOf(IntPtr h)
    {
        StringBuilder sb = new StringBuilder(512);
        GetWindowText(h, sb, 512);
        return sb.ToString();
    }

    private static IntPtr FindTopLevel(string part)
    {
        _found = new List<IntPtr>();
        EnumWindows(Collect, IntPtr.Zero);
        // 同名的顶层窗口可能不止一个（隐藏的消息窗、提示窗），挑"可见且面积最大"的那个，
        // 否则会挑到一个没有子控件的壳，然后报 input not found。
        IntPtr best = IntPtr.Zero;
        long bestArea = -1;
        foreach (IntPtr h in _found)
        {
            string t = TitleOf(h);
            if (string.IsNullOrEmpty(t) || t.IndexOf(part, StringComparison.OrdinalIgnoreCase) < 0) continue;
            if (!IsWindowVisible(h)) continue;
            // 资源管理器窗口的标题里也可能带 NoteRAG（比如停在源码目录），必须排除：
            // 只认 WinForms 窗口，否则会挑到一个没有输入框的 CabinetWClass。
            string cls = ClassOf(h);
            if (cls.IndexOf("WindowsForms10", StringComparison.OrdinalIgnoreCase) < 0) continue;
            RECT r;
            if (!GetWindowRect(h, out r)) continue;
            long area = (long)(r.Right - r.Left) * (r.Bottom - r.Top);
            if (area > bestArea) { bestArea = area; best = h; }
        }
        return best;
    }

    private static IntPtr FindInput(IntPtr root)
    {
        _found = new List<IntPtr>();
        EnumChildWindows(root, Collect, IntPtr.Zero);
        // 答案气泡里的 RichTextBox 是只读的（ES_READONLY），必须挑一个可编辑的，
        // 否则会粘到只读控件上，什么都不发生。
        IntPtr anyRich = IntPtr.Zero;
        IntPtr anyEdit = IntPtr.Zero;
        foreach (IntPtr h in _found)
        {
            string c = ClassOf(h);
            bool rich = c.IndexOf("RichEdit", StringComparison.OrdinalIgnoreCase) >= 0;
            bool edit = rich || c.IndexOf("EDIT", StringComparison.OrdinalIgnoreCase) >= 0;
            if (!edit) continue;
            if (rich && anyRich == IntPtr.Zero) anyRich = h;
            if (anyEdit == IntPtr.Zero) anyEdit = h;
            if (!IsReadOnly(h))
            {
                Log("input class=" + c + " (editable)");
                return h;
            }
        }
        IntPtr fallback = anyRich != IntPtr.Zero ? anyRich : anyEdit;
        if (fallback != IntPtr.Zero) Console.WriteLine("input class=" + ClassOf(fallback) + " (fallback)");
        return fallback;
    }

    private static IntPtr FindSendButton(IntPtr root)
    {
        _found = new List<IntPtr>();
        EnumChildWindows(root, Collect, IntPtr.Zero);
        foreach (IntPtr h in _found)
        {
            string c = ClassOf(h);
            if (c.IndexOf("BUTTON", StringComparison.OrdinalIgnoreCase) < 0) continue;
            string t = TitleOf(h).Trim();
            if (t == "发送" || t.IndexOf("发送", StringComparison.Ordinal) >= 0) return h;
        }
        return IntPtr.Zero;
    }

    private static bool IsReadOnly(IntPtr h)
    {
        const int GWL_STYLE = -16;
        const int ES_READONLY = 0x0800;
        long style;
        if (IntPtr.Size == 8) style = GetWindowLongPtr64(h, GWL_STYLE).ToInt64();
        else style = GetWindowLong32(h, GWL_STYLE);
        return (style & ES_READONLY) != 0;
    }

    [DllImport("user32.dll", EntryPoint = "GetWindowLong")]
    private static extern int GetWindowLong32(IntPtr h, int n);

    [DllImport("user32.dll", EntryPoint = "GetWindowLongPtr")]
    private static extern IntPtr GetWindowLongPtr64(IntPtr h, int n);

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            return Run(args);
        }
        catch (Exception ex)
        {
            Log("FATAL " + ex);
            return 9;
        }
    }

    private static void Log(string line)
    {
        try
        {
            Console.WriteLine(line);
            System.IO.File.AppendAllText(
                System.IO.Path.Combine(System.IO.Path.GetTempPath(), "send_ask.log"),
                DateTime.Now.ToString("HH:mm:ss ") + line + Environment.NewLine);
        }
        catch { }
    }

    private static int Run(string[] args)
    {
        if (args.Length < 3)
        {
            Log("usage: send_ask.exe <out.png> <waitSeconds> <question...>");
            return 1;
        }
        string outPath = args[0];
        int waitSec;
        if (!int.TryParse(args[1], out waitSec)) waitSec = 20;
        StringBuilder q = new StringBuilder();
        for (int i = 2; i < args.Length; i++)
        {
            if (q.Length > 0) q.Append(' ');
            q.Append(args[i]);
        }

        SetProcessDPIAware();

        IntPtr main = FindTopLevel("NoteRAG");
        if (main == IntPtr.Zero)
        {
            Log("window not found");
            return 2;
        }
        ShowWindow(main, SW_RESTORE);
        Thread.Sleep(700);
        SetForegroundWindow(main);
        Thread.Sleep(300);

        // 切到对话页（0=chat）。主程序监听 NoteRAG.ActivatePanel.Message 广播。
        uint navMsg = RegisterWindowMessage("NoteRAG.ActivatePanel.Message");
        if (navMsg != 0) PostMessage(HWND_BROADCAST, navMsg, (IntPtr)0, IntPtr.Zero);
        Thread.Sleep(900);

        IntPtr edit = FindInput(main);
        if (edit == IntPtr.Zero)
        {
            Log("input not found");
            return 3;
        }
        Clipboard.SetText(q.ToString());
        SendMessage(edit, EM_SETSEL, IntPtr.Zero, (IntPtr)(-1)); // 全选，粘贴时整段替换
        SendMessage(edit, WM_SETFOCUS, IntPtr.Zero, IntPtr.Zero);
        SendMessage(edit, WM_PASTE, IntPtr.Zero, IntPtr.Zero);
        Thread.Sleep(600);

        SendMessage(edit, WM_KEYDOWN, (IntPtr)VK_RETURN, IntPtr.Zero);
        SendMessage(edit, WM_KEYUP, (IntPtr)VK_RETURN, IntPtr.Zero);
        Thread.Sleep(400);

        // 回车不一定能触发发送（取决于页面怎么接 Enter），补一记按钮点击。
        IntPtr send = FindSendButton(main);
        if (send != IntPtr.Zero)
        {
            SendMessage(send, BM_CLICK, IntPtr.Zero, IntPtr.Zero);
            Log("clicked button: " + TitleOf(send));
        }
        else
        {
            // 「发送」是自绘控件，没有原生句柄，只能按几何位置真点一下：
            // 它就在输入框右边，垂直居中对齐。
            RECT er;
            GetWindowRect(edit, out er);
            int cy = (er.Top + er.Bottom) / 2;
            int cx = er.Right + (er.Bottom - er.Top) * 3 / 2;
            Log("edit rect=" + er.Left + "," + er.Top + "," + er.Right + "," + er.Bottom
                + " -> click " + cx + "," + cy);
            SetCursorPos(cx, cy);
            Thread.Sleep(150);
            mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(60);
            mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, UIntPtr.Zero);
            Log("mouse clicked send area");
        }
        Log("sent: " + q);

        Thread.Sleep(waitSec * 1000);

        RECT r;
        GetWindowRect(main, out r);
        int w = r.Right - r.Left;
        int h2 = r.Bottom - r.Top;
        using (Bitmap bmp = new Bitmap(w, h2))
        {
            using (Graphics g = Graphics.FromImage(bmp))
            {
                IntPtr hdc = g.GetHdc();
                PrintWindow(main, hdc, 2);
                g.ReleaseHdc(hdc);
            }
            bmp.Save(outPath, ImageFormat.Png);
        }
        Log("saved " + outPath + " " + w + "x" + h2);
        return 0;
    }
}
