using System;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;

namespace NoteRAG.App
{
    /// <summary>
    /// COM 全局接口表（IGlobalInterfaceTable）安全包装：
    /// 让 OneNote 在 OnConnection 传入的活 Application 实例可在 dllhost.exe 内任意线程安全编组取用，
    /// 彻底消除跨进程 CoCreateInstance 的 CO_E_SERVER_EXEC_FAILURE (0x80080005) 与线程套间异常。
    /// </summary>
    public static class ComGitHolder
    {
        [ComImport]
        [Guid("00000146-0000-0000-C000-000000000046")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IGlobalInterfaceTable
        {
            uint RegisterInterfaceInGlobal([MarshalAs(UnmanagedType.IUnknown)] object pUnk, ref Guid riid);
            void RevokeInterfaceFromGlobal(uint dwCookie);
            [return: MarshalAs(UnmanagedType.IUnknown)]
            object GetInterfaceFromGlobal(uint dwCookie, ref Guid riid);
        }

        [DllImport("ole32.dll", PreserveSig = true)]
        private static extern int CoCreateInstance(ref Guid rclsid, IntPtr pUnkOuter, uint dwClsContext,
            ref Guid riid, out IntPtr ppv);

        private static readonly object Sync = new object();
        private static IGlobalInterfaceTable _git;
        private static uint _cookie;
        private static object _rawFallback;

        private static IGlobalInterfaceTable EnsureGit()
        {
            if (_git != null) return _git;
            Guid clsid = new Guid("00000323-0000-0000-C000-000000000046"); // StdGlobalInterfaceTable
            Guid iid = new Guid("00000146-0000-0000-C000-000000000046");
            IntPtr ptr;
            int hr = CoCreateInstance(ref clsid, IntPtr.Zero, 1, ref iid, out ptr);
            if (hr == 0 && ptr != IntPtr.Zero)
            {
                try { _git = (IGlobalInterfaceTable)Marshal.GetObjectForIUnknown(ptr); }
                finally { Marshal.Release(ptr); }
            }
            return _git;
        }

        public static void Register(object oneNoteApp)
        {
            lock (Sync)
            {
                _rawFallback = oneNoteApp;
                if (oneNoteApp == null) return;
                try
                {
                    IGlobalInterfaceTable git = EnsureGit();
                    if (git != null)
                    {
                        if (_cookie != 0)
                        {
                            try { git.RevokeInterfaceFromGlobal(_cookie); } catch { }
                            _cookie = 0;
                        }
                        Guid iidApp = new Guid("452AC71A-B655-4967-A208-A4CC39DD7949"); // OneNote IApplication (绕过 IDispatch / TypeLib)
                        try { _cookie = git.RegisterInterfaceInGlobal(oneNoteApp, ref iidApp); }
                        catch
                        {
                            Guid iidUnk = new Guid("00000000-0000-0000-C000-000000000046");
                            _cookie = git.RegisterInterfaceInGlobal(oneNoteApp, ref iidUnk);
                        }
                    }
                }
                catch { }
            }
        }

        public static void Revoke()
        {
            lock (Sync)
            {
                if (_git != null && _cookie != 0)
                {
                    try { _git.RevokeInterfaceFromGlobal(_cookie); } catch { }
                    _cookie = 0;
                }
                if (_rawFallback != null && Marshal.IsComObject(_rawFallback))
                {
                    try { Marshal.FinalReleaseComObject(_rawFallback); } catch { }
                }
                _rawFallback = null;
                if (_git != null && Marshal.IsComObject(_git))
                {
                    try { Marshal.FinalReleaseComObject(_git); } catch { }
                }
                _git = null;
            }
        }

        public static bool HasRegisteredApp
        {
            get { lock (Sync) { return _cookie != 0 || _rawFallback != null; } }
        }

        /// <summary>获取当前线程可用的 OneNote Application 代理；shouldRelease 指示调用方用完后是否需要 ReleaseComObject。</summary>
        public static object AcquireForCurrentThread(out bool shouldRelease)
        {
            shouldRelease = false;
            lock (Sync)
            {
                if (_git != null && _cookie != 0)
                {
                    try
                    {
                        Guid iidApp = new Guid("452AC71A-B655-4967-A208-A4CC39DD7949");
                        object marshaled = _git.GetInterfaceFromGlobal(_cookie, ref iidApp);
                        if (marshaled != null)
                        {
                            shouldRelease = true;
                            return marshaled;
                        }
                    }
                    catch
                    {
                        try
                        {
                            Guid iidUnk = new Guid("00000000-0000-0000-C000-000000000046");
                            object marshaled = _git.GetInterfaceFromGlobal(_cookie, ref iidUnk);
                            if (marshaled != null)
                            {
                                shouldRelease = true;
                                return marshaled;
                            }
                        }
                        catch { }
                    }
                }
                return _rawFallback;
            }
        }
    }

    [DataContract]
    public class BridgeRequest
    {
        [DataMember] public string Action { get; set; }
        [DataMember] public string Markdown { get; set; }
        [DataMember] public string PageId { get; set; }
        [DataMember] public string Title { get; set; }
        [DataMember] public string Notebook { get; set; }
        [DataMember] public string Section { get; set; }
    }

    [DataContract]
    public class BridgeResponse
    {
        [DataMember] public bool Ok { get; set; }
        [DataMember] public string Message { get; set; }
        [DataMember] public string PageId { get; set; }
        [DataMember] public string SectionId { get; set; }
        [DataMember] public string Notebook { get; set; }
        [DataMember] public string Section { get; set; }
        [DataMember] public string Title { get; set; }
        [DataMember] public string LastModified { get; set; }
        [DataMember] public string Markdown { get; set; }
    }

    [DataContract]
    public class RibbonAiTaskPayload
    {
        [DataMember] public string TaskKind { get; set; } // summary | todo | polish
        [DataMember] public string Title { get; set; }
        [DataMember] public string Content { get; set; }
        [DataMember] public long CreatedTicks { get; set; }
    }

    /// <summary>
    /// Connect.dll（运行在 OneNote 会话内）与 NoteRAG.exe（右侧现代侧边栏）之间的高速本地命名管道桥接。
    /// 让右侧栏读取当前页、一键把 AI 回答写回笔记、同步开关状态全部共享 Connect.dll 的 100% 可靠实例。
    /// </summary>
    public static class OneNoteBridge
    {
        public static string PipeName
        {
            get
            {
                int sid = 0;
                try { sid = Process.GetCurrentProcess().SessionId; } catch { }
                return "NoteRAG.OneNoteBridge.S" + sid;
            }
        }

        public static string RibbonTaskFilePath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");
                try { Directory.CreateDirectory(dir); } catch { }
                return Path.Combine(dir, "ribbon_ai_task.json");
            }
        }

        public static void WriteRibbonTask(RibbonAiTaskPayload payload)
        {
            try
            {
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(RibbonAiTaskPayload));
                using (FileStream fs = File.Create(RibbonTaskFilePath))
                    ser.WriteObject(fs, payload);
            }
            catch { }
        }

        public static RibbonAiTaskPayload ConsumeRibbonTask()
        {
            try
            {
                string p = RibbonTaskFilePath;
                if (!File.Exists(p)) return null;
                RibbonAiTaskPayload payload;
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(RibbonAiTaskPayload));
                using (FileStream fs = File.OpenRead(p))
                    payload = (RibbonAiTaskPayload)ser.ReadObject(fs);
                try { File.Delete(p); } catch { }
                if (payload == null) return null;
                // 超过 30 秒的遗留任务自动丢弃，避免下次启动 OneNote 时误触发历史点击
                if (payload.CreatedTicks > 0)
                {
                    long ageTicks = DateTime.UtcNow.Ticks - payload.CreatedTicks;
                    if (ageTicks > TimeSpan.FromSeconds(30).Ticks || ageTicks < -TimeSpan.FromMinutes(5).Ticks)
                        return null;
                }
                return payload;
            }
            catch { return null; }
        }

        internal static string RibbonNavFilePathOverride;
        internal static string NavLogPathOverride;

        public static string RibbonNavFilePath
        {
            get
            {
                if (!string.IsNullOrEmpty(RibbonNavFilePathOverride)) return RibbonNavFilePathOverride;
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");
                try { Directory.CreateDirectory(dir); } catch { }
                return Path.Combine(dir, "ribbon_nav.txt");
            }
        }

        public static void LogNavTrace(string line)
        {
            try
            {
                string logPath = !string.IsNullOrEmpty(NavLogPathOverride)
                    ? NavLogPathOverride
                    : Path.Combine(
                        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"),
                        "ribbon_nav.log");
                string dir = Path.GetDirectoryName(logPath);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                File.AppendAllText(logPath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + line + Environment.NewLine,
                    Encoding.UTF8);
            }
            catch { }
        }

        public static void WriteNavigationRequest(string tab)
        {
            if (string.IsNullOrEmpty(tab)) return;
            try
            {
                string payload = tab.Trim() + "|" + DateTime.UtcNow.Ticks;
                File.WriteAllText(RibbonNavFilePath, payload, Encoding.UTF8);
                LogNavTrace("WriteNavigationRequest tab=" + tab.Trim());
            }
            catch { }
        }

        public static string ConsumeNavigationRequest()
        {
            try
            {
                string p = RibbonNavFilePath;
                if (!File.Exists(p)) return "";
                string raw = File.ReadAllText(p, Encoding.UTF8);
                try { File.Delete(p); } catch { }
                if (string.IsNullOrWhiteSpace(raw)) return "";
                string[] parts = raw.Split('|');
                string tab = parts.Length > 0 ? parts[0].Trim() : "";
                if (parts.Length > 1)
                {
                    long ticks;
                    if (long.TryParse(parts[1], out ticks) && ticks > 0)
                    {
                        long ageTicks = DateTime.UtcNow.Ticks - ticks;
                        if (ageTicks > TimeSpan.FromSeconds(15).Ticks || ageTicks < -TimeSpan.FromMinutes(5).Ticks)
                        {
                            LogNavTrace("ConsumeNavigationRequest expired tab=" + tab);
                            return "";
                        }
                    }
                }
                LogNavTrace("ConsumeNavigationRequest tab=" + tab);
                return tab;
            }
            catch { return ""; }
        }

        internal static string MergePendingTab(string existingPending, string requestedMapped)
        {
            string mapped = (requestedMapped == "kb" || requestedMapped == "settings" || requestedMapped == "history")
                ? requestedMapped : "chat";
            if (mapped == "chat" && !string.IsNullOrEmpty(existingPending) && existingPending != "chat")
                return existingPending;
            return mapped;
        }

        public static bool IsBridgeAlive()
        {
            BridgeResponse r = Call(new BridgeRequest { Action = "ping" }, 180);
            return r != null && r.Ok;
        }

        public static BridgeResponse Call(BridgeRequest req, int connectTimeoutMs)
        {
            if (req == null) return null;
            try
            {
                using (NamedPipeClientStream pipe = new NamedPipeClientStream(".", PipeName, PipeDirection.InOut, PipeOptions.None))
                {
                    pipe.Connect(connectTimeoutMs);
                    byte[] reqBytes = Serialize(req);
                    byte[] lenPrefix = BitConverter.GetBytes(reqBytes.Length);
                    pipe.Write(lenPrefix, 0, 4);
                    pipe.Write(reqBytes, 0, reqBytes.Length);
                    pipe.Flush();

                    byte[] respLenBuf = ReadExact(pipe, 4);
                    if (respLenBuf == null) return null;
                    int respLen = BitConverter.ToInt32(respLenBuf, 0);
                    if (respLen <= 0 || respLen > 16 * 1024 * 1024) return null;
                    byte[] respBytes = ReadExact(pipe, respLen);
                    if (respBytes == null) return null;
                    return Deserialize<BridgeResponse>(respBytes);
                }
            }
            catch
            {
                return null;
            }
        }

        internal static byte[] ReadExact(Stream s, int count)
        {
            byte[] buf = new byte[count];
            int off = 0;
            while (off < count)
            {
                int n = s.Read(buf, off, count - off);
                if (n <= 0) return null;
                off += n;
            }
            return buf;
        }

        internal static byte[] Serialize<T>(T obj)
        {
            DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(T));
            using (MemoryStream ms = new MemoryStream())
            {
                ser.WriteObject(ms, obj);
                return ms.ToArray();
            }
        }

        internal static T Deserialize<T>(byte[] bytes) where T : class
        {
            DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(T));
            using (MemoryStream ms = new MemoryStream(bytes))
                return ser.ReadObject(ms) as T;
        }
    }

    public sealed class OneNoteBridgeServer : IDisposable
    {
        private readonly Action _onSettingsRefreshed;
        private volatile bool _stopped;
        private Thread _acceptThread;

        public OneNoteBridgeServer(Action onSettingsRefreshed)
        {
            _onSettingsRefreshed = onSettingsRefreshed;
        }

        public void Start()
        {
            if (_acceptThread != null) return;
            _acceptThread = new Thread(AcceptLoop);
            _acceptThread.IsBackground = true;
            _acceptThread.Name = "NoteRAG_BridgeServer";
            _acceptThread.Start();
        }

        private void AcceptLoop()
        {
            while (!_stopped)
            {
                NamedPipeServerStream server = null;
                try
                {
                    server = new NamedPipeServerStream(
                        OneNoteBridge.PipeName,
                        PipeDirection.InOut,
                        NamedPipeServerStream.MaxAllowedServerInstances,
                        PipeTransmissionMode.Byte,
                        PipeOptions.None);
                    server.WaitForConnection();
                    if (_stopped) { server.Dispose(); break; }

                    NamedPipeServerStream clientPipe = server;
                    server = null;
                    ThreadPool.QueueUserWorkItem(delegate { HandleClient(clientPipe); });
                }
                catch
                {
                    if (server != null) try { server.Dispose(); } catch { }
                    if (!_stopped) Thread.Sleep(200);
                }
            }
        }

        private void HandleClient(NamedPipeServerStream pipe)
        {
            using (pipe)
            {
                try
                {
                    byte[] lenBuf = OneNoteBridge.ReadExact(pipe, 4);
                    if (lenBuf == null) return;
                    int len = BitConverter.ToInt32(lenBuf, 0);
                    if (len <= 0 || len > 16 * 1024 * 1024) return;
                    byte[] body = OneNoteBridge.ReadExact(pipe, len);
                    if (body == null) return;

                    BridgeRequest req = OneNoteBridge.Deserialize<BridgeRequest>(body);
                    BridgeResponse resp = Dispatch(req);
                    byte[] outBytes = OneNoteBridge.Serialize(resp);
                    byte[] outLen = BitConverter.GetBytes(outBytes.Length);
                    pipe.Write(outLen, 0, 4);
                    pipe.Write(outBytes, 0, outBytes.Length);
                    pipe.Flush();
                }
                catch { }
            }
        }

        private BridgeResponse Dispatch(BridgeRequest req)
        {
            BridgeResponse resp = new BridgeResponse();
            if (req == null || string.IsNullOrEmpty(req.Action)) return resp;

            if (req.Action == "ping")
            {
                resp.Ok = true;
                resp.Message = "pong";
                return resp;
            }
            if (req.Action == "refresh_settings")
            {
                if (_onSettingsRefreshed != null)
                {
                    try { _onSettingsRefreshed(); } catch { }
                }
                resp.Ok = true;
                return resp;
            }
            if (req.Action == "get_current_meta")
            {
                OneNoteCurrentPage meta = OneNoteComService.GetCurrentPageMetaLocal();
                resp.Ok = meta.Ok;
                resp.PageId = meta.PageId;
                resp.SectionId = meta.SectionId;
                resp.Notebook = meta.Notebook;
                resp.Section = meta.Section;
                resp.Title = meta.Title;
                resp.LastModified = meta.LastModified;
                resp.Message = meta.Error;
                return resp;
            }
            if (req.Action == "get_current_page")
            {
                OneNoteCurrentPage pg = OneNoteComService.GetCurrentPageLocal();
                resp.Ok = pg.Ok;
                resp.PageId = pg.PageId;
                resp.SectionId = pg.SectionId;
                resp.Notebook = pg.Notebook;
                resp.Section = pg.Section;
                resp.Title = pg.Title;
                resp.LastModified = pg.LastModified;
                resp.Markdown = pg.Markdown;
                resp.Message = pg.Error;
                return resp;
            }
            if (req.Action == "insert_markdown")
            {
                MarkdownActionResult r = LiveMarkdownEngine.InsertMarkdownToActivePageLocal(req.Markdown ?? "");
                resp.Ok = r.Ok;
                resp.Message = r.Message;
                return resp;
            }
            if (req.Action == "navigate")
            {
                string err;
                resp.Ok = OneNoteComService.NavigateToPageLocal(req.PageId, req.Title, req.Notebook, req.Section, out err);
                resp.Message = err;
                return resp;
            }
            return resp;
        }

        public void Dispose()
        {
            _stopped = true;
            try
            {
                using (NamedPipeClientStream wake = new NamedPipeClientStream(".", OneNoteBridge.PipeName, PipeDirection.InOut))
                    wake.Connect(50);
            }
            catch { }
        }
    }
}
