using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Interop.OneNote;

namespace NoteRAG.App
{
    public interface ISourceNavigator
    {
        bool Navigate(SourceInfo info);
    }

    /// <summary>通过 OneNote 官方 COM 自动化接口直接打开唯一匹配的笔记页面（或分区）。</summary>
    public class OneNoteSourceNavigator : ISourceNavigator
    {
        private readonly MainForm _host;

        // ★ 0.5.33：OneNote 的 CLSID 在本机注册成「托管 InprocServer（PIA）+ 缺失的类型库」，
        // 直接用 TypeLib/IDispatch (InvokeMember) 会抛 TYPE_E_LIBNOTREGISTERED。
        // 全程通过 CLSCTX_LOCAL_SERVER + 纯接口 vtable (IApplicationCOM) 直接调用 ONENOTE.EXE 本体，完全绕过缺失的类型库。
        private const uint CLSCTX_LOCAL_SERVER = 4;
        private const string OneNoteClsid = "DC67E480-C3CB-49F8-8232-60B0C2056C8E";

        [DllImport("ole32.dll", PreserveSig = true)]
        private static extern int CoCreateInstance(ref Guid rclsid, IntPtr pUnkOuter, uint dwClsContext,
                                                  ref Guid riid, out IntPtr ppv);

        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern int GetWindowTextLength(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        public OneNoteSourceNavigator(MainForm host)
        {
            _host = host;
        }

        private static IApplicationCOM CreateOneNoteLocalServer()
        {
            try
            {
                Microsoft.Office.Interop.OneNote.Application app = new Microsoft.Office.Interop.OneNote.Application();
                IApplicationCOM typed = app as IApplicationCOM;
                if (typed != null) return typed;
            }
            catch { }

            Guid clsid = new Guid(OneNoteClsid);
            Guid iidUnknown = new Guid("00000000-0000-0000-C000-000000000046");
            IntPtr punk = IntPtr.Zero;
            int hr = CoCreateInstance(ref clsid, IntPtr.Zero, CLSCTX_LOCAL_SERVER, ref iidUnknown, out punk);
            if (hr != 0)
                throw new COMException("无法启动 OneNote。请确认桌面版 OneNote 已安装并能正常打开。", hr);
            try { return Marshal.GetObjectForIUnknown(punk) as IApplicationCOM; }
            finally { if (punk != IntPtr.Zero) Marshal.Release(punk); }
        }

        public bool Navigate(SourceInfo info)
        {
            string title = SafeTitle(info);
            string displayTitle = OneNotePageLocator.NormalizeTitle(title);
            if (string.IsNullOrEmpty(displayTitle)) displayTitle = title;

            Log("Navigate 开始 | title=" + title +
                " | pageId=" + (info == null || string.IsNullOrEmpty(info.PageId) ? "(无)" : info.PageId) +
                " | notebook=" + (info == null ? "" : (info.Notebook ?? "")) +
                " | section=" + (info == null ? "" : (info.Section ?? "")));

            return SourceNavigationDispatcher.Execute(
                info,
                delegate(SourceInfo s)
                {
                    string localErr;
                    if (OneNoteComService.NavigateToPageLocal(s.PageId ?? "", title, s.Notebook ?? "", s.Section ?? "", out localErr))
                    {
                        Log("Navigate 成功 [local] | title=" + displayTitle);
                        BringOneNoteToFront();
                        Succeed("已在 OneNote 中打开《" + displayTitle + "》");
                        return "";
                    }
                    string reason = string.IsNullOrEmpty(localErr) ? "未匹配到" : localErr;
                    Log("Navigate 未命中 [local] | title=" + displayTitle + " | reason=" + reason);
                    return reason;
                },
                delegate(SourceInfo s)
                {
                    BridgeResponse br = OneNoteBridge.Call(new BridgeRequest
                    {
                        Action = "navigate",
                        PageId = s.PageId ?? "",
                        Title = title,
                        Notebook = s.Notebook ?? "",
                        Section = s.Section ?? ""
                    }, 1500);
                    if (br != null && br.Ok)
                    {
                        Log("Navigate 成功 [bridge] | title=" + displayTitle);
                        BringOneNoteToFront();
                        Succeed("已在 OneNote 中打开《" + displayTitle + "》");
                        return "";
                    }
                    string reason = br == null ? "bridge无响应" : (string.IsNullOrEmpty(br.Message) ? "bridge未命中" : br.Message);
                    Log("Navigate 未命中 [bridge] | title=" + displayTitle + " | reason=" + reason);
                    return reason;
                },
                delegate(SourceInfo s)
                {
                    return NavigateViaLocalServerFallback(s, title, displayTitle);
                });
        }

        private bool NavigateViaLocalServerFallback(SourceInfo info, string title, string displayTitle)
        {
            IApplicationCOM app = null;
            try
            {
                app = CreateOneNoteLocalServer();
                if (app == null)
                {
                    Log("CreateOneNoteLocalServer 返回 null");
                    return Fail("未检测到 OneNote 桌面版，无法打开来源笔记");
                }
                Log("OneNote COM 已创建（CLSCTX_LOCAL_SERVER 早绑定 vtable）");

                if (info != null && !string.IsNullOrEmpty(info.PageId))
                {
                    try
                    {
                        app.NavigateTo(info.PageId, "", false);
                        Log("按 PageId 精确跳转成功，目标ID=" + info.PageId);
                        BringOneNoteToFront();
                        Succeed("已在 OneNote 中打开《" + displayTitle + "》");
                        return true;
                    }
                    catch (Exception idEx)
                    {
                        Log("按 PageId 跳转失败，回退名称匹配：" + idEx.Message);
                    }
                }

                string pageId = "";
                try
                {
                    string hierarchy;
                    app.GetHierarchy("", HierarchyScope.hsNotebooks, out hierarchy, XMLSchema.xs2013);
                    Log("GetHierarchy(1) 长度=" + (hierarchy == null ? 0 : hierarchy.Length));
                    pageId = OneNotePageLocator.FindPageId(hierarchy, info);
                    Log("FindPageId(1) 结果=" + (string.IsNullOrEmpty(pageId) ? "(空)" : pageId));
                }
                catch (Exception ex) { Log("GetHierarchy(1) 异常：" + ex.Message); }

                if (string.IsNullOrEmpty(pageId))
                {
                    try
                    {
                        string pages;
                        app.GetHierarchy("", HierarchyScope.hsPages, out pages, XMLSchema.xs2013);
                        Log("GetHierarchy(4) 长度=" + (pages == null ? 0 : pages.Length));
                        pageId = OneNotePageLocator.FindPageId(pages, info);
                        Log("FindPageId(4) 结果=" + (string.IsNullOrEmpty(pageId) ? "(空)" : pageId));
                    }
                    catch (Exception ex) { Log("GetHierarchy(4) 异常：" + ex.Message); }
                }

                if (string.IsNullOrEmpty(pageId))
                {
                    Log("定位失败：未唯一匹配到页面或分区");
                    return Fail("找到了来源文件，但无法在当前 OneNote 笔记本中唯一匹配页面“" + title + "”");
                }

                app.NavigateTo(pageId, "", false);
                Log("NavigateTo 已调用，目标ID=" + pageId);
                BringOneNoteToFront();
                Succeed("已在 OneNote 中打开《" + displayTitle + "》");
                Log("Navigate 成功");
                return true;
            }
            catch (Exception ex)
            {
                Exception cause = ex is System.Reflection.TargetInvocationException && ex.InnerException != null
                    ? ex.InnerException : ex;
                Log("Navigate 异常：" + cause.Message);
                return Fail("跳转到 OneNote 来源失败：" + cause.Message);
            }
            finally
            {
                if (app != null && Marshal.IsComObject(app))
                {
                    try { Marshal.ReleaseComObject(app); } catch { }
                }
            }
        }

        /// <summary>枚举可见窗口，按标题含 "OneNote" 找到主窗口并置前（SW_RESTORE + SetForegroundWindow）。</summary>
        private static void BringOneNoteToFront()
        {
            try
            {
                IntPtr hwnd = IntPtr.Zero;
                EnumWindows(delegate(IntPtr h, IntPtr p)
                {
                    if (!IsWindowVisible(h)) return true;
                    int len = GetWindowTextLength(h);
                    if (len <= 0) return true;
                    StringBuilder sb = new StringBuilder(len + 1);
                    GetWindowText(h, sb, sb.Capacity);
                    if (sb.ToString().IndexOf("OneNote", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        hwnd = h;
                        return false;
                    }
                    return true;
                }, IntPtr.Zero);
                if (hwnd != IntPtr.Zero)
                {
                    ShowWindow(hwnd, 9);            // SW_RESTORE
                    SetForegroundWindow(hwnd);
                }
            }
            catch { }
        }

        private bool Fail(string message)
        {
            Log("提示(失败)：" + message);
            if (_host != null && !_host.IsDisposed)
            {
                try
                {
                    if (_host.InvokeRequired) _host.BeginInvoke(new Action(delegate { _host.ShowToast(message); }));
                    else _host.ShowToast(message);
                }
                catch { }
            }
            return false;
        }

        private void Succeed(string message)
        {
            Log("提示(成功)：" + message);
            if (_host != null && !_host.IsDisposed)
            {
                try
                {
                    if (_host.InvokeRequired) _host.BeginInvoke(new Action(delegate { _host.ShowToast(message); }));
                    else _host.ShowToast(message);
                }
                catch { }
            }
        }

        internal static string LogPathOverride = null;

        internal static void Log(string line)
        {
            try
            {
                string logPath = LogPathOverride;
                if (string.IsNullOrEmpty(logPath))
                {
                    string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");
                    Directory.CreateDirectory(dir);
                    logPath = Path.Combine(dir, "nav.log");
                }
                else
                {
                    string parent = Path.GetDirectoryName(logPath);
                    if (!string.IsNullOrEmpty(parent)) Directory.CreateDirectory(parent);
                }
                File.AppendAllText(logPath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + line + Environment.NewLine,
                    Encoding.UTF8);
            }
            catch { }
        }

        private static string SafeTitle(SourceInfo info)
        {
            return info == null ? "未知" : (info.PageHint ?? info.RawTitle ?? "未知");
        }
    }
}
