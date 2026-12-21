using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using Microsoft.Office.Interop.OneNote;

namespace NoteRAG.App
{
    public class OneNoteSectionItem
    {
        public string Notebook;
        public string Section;
        public string SectionId;
        public override string ToString()
        {
            return string.IsNullOrEmpty(Notebook) ? Section : (Notebook + " / " + Section);
        }
    }

    public class OneNoteCurrentPage
    {
        public bool Ok;
        public string PageId;
        public string SectionId;
        public string Notebook;
        public string Section;
        public string Title;
        public string LastModified;
        public string Markdown;
        public string Error;
    }

    public class OneNoteDirectExportResult
    {
        public bool Attempted;
        public bool Ok;
        public int TotalPages;
        public int ExportedPages;
        public int SkippedPages;
        public int FailedPages;
        public string Message = "";
    }

    public class OneNoteWriteResult
    {
        public bool Ok;
        public string PageId;
        public string SectionId;
        public string Title;
        public string LastModified;
        public bool CreatedConflictCopy;
        public string Message;
        public List<string> Warnings = new List<string>();
    }

    /// <summary>
    /// OneNote 桌面版实时 COM 读写服务（所有 COM 调用均在 STA 线程执行并显式释放 RCW）。
    /// 提供：
    ///   1. 实时直读全部页面并增量导出为 Markdown + 维护稳定 PageId 映射表
    ///   2. 读取当前 OneNote 活动页面正文（用于"分析当前页"）
    ///   3. 列出所有可写入的笔记本/分区
    ///   4. 将 Markdown 保存/更新为 OneNote 页面（带冲突检测，冲突时自动建副本，绝不覆盖原文）
    /// </summary>
    public static class OneNoteComService
    {
        private const uint CLSCTX_LOCAL_SERVER = 4;
        private const string OneNoteClsid = "DC67E480-C3CB-49F8-8232-60B0C2056C8E";
        private const string OneNoteNs = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        private static readonly object _hierarchyCacheLock = new object();
        private static readonly Dictionary<string, string> _hierarchyNameCache =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        [DllImport("ole32.dll", PreserveSig = true)]
        private static extern int CoCreateInstance(ref Guid rclsid, IntPtr pUnkOuter, uint dwClsContext,
            ref Guid riid, out IntPtr ppv);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private static T RunOnSta<T>(Func<T> work)
        {
            if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
                return work();
            T result = default(T);
            Exception captured = null;
            Thread t = new Thread(delegate()
            {
                try { result = work(); }
                catch (Exception ex) { captured = ex; }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.IsBackground = true;
            t.Start();
            t.Join();
            if (captured != null) throw captured;
            return result;
        }

        internal static object AcquireOneNoteApp(out bool shouldRelease)
        {
            shouldRelease = true;
            Exception lastEx = null;
            for (int attempt = 0; attempt < 3; attempt++)
            {
                try
                {
                    return new Microsoft.Office.Interop.OneNote.Application();
                }
                catch (COMException ex)
                {
                    lastEx = ex;
                    if (attempt < 2) Thread.Sleep(200 * (attempt + 1));
                }
                catch (Exception ex)
                {
                    lastEx = ex;
                    break;
                }
            }

            try
            {
                Type appType = Type.GetTypeFromProgID("OneNote.Application");
                if (appType != null) return Activator.CreateInstance(appType);
            }
            catch { }

            Guid clsid = new Guid(OneNoteClsid);
            Guid iidUnknown = new Guid("00000000-0000-0000-C000-000000000046");
            IntPtr punk = IntPtr.Zero;
            int hr = CoCreateInstance(ref clsid, IntPtr.Zero, CLSCTX_LOCAL_SERVER, ref iidUnknown, out punk);
            if (hr != 0)
            {
                if (lastEx != null) throw lastEx;
                return null;
            }
            try { return Marshal.GetObjectForIUnknown(punk); }
            finally { if (punk != IntPtr.Zero) Marshal.Release(punk); }
        }

        private static object CreateOneNoteApp()
        {
            bool ignored;
            return AcquireOneNoteApp(out ignored);
        }

        private static void ReleaseCom(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try { Marshal.ReleaseComObject(obj); } catch { }
            }
        }

        private static void ReleaseCom(object obj, bool allowRelease)
        {
            if (allowRelease && obj != null && Marshal.IsComObject(obj))
            {
                try { Marshal.ReleaseComObject(obj); } catch { }
            }
        }

        private static string InvokeGetHierarchy(object app, string startNodeId, int scope)
        {
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                string xml;
                onApp.GetHierarchy(startNodeId ?? "", (HierarchyScope)scope, out xml, XMLSchema.xs2013);
                return xml ?? "";
            }
            Type t = app.GetType();
            object ret = t.InvokeMember("GetHierarchy", BindingFlags.InvokeMethod, null, app,
                new object[] { startNodeId, scope });
            return Convert.ToString(ret) ?? "";
        }

        private static string InvokeGetPageContent(object app, string pageId)
        {
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                string xml;
                onApp.GetPageContent(pageId, out xml, PageInfo.piBasic, XMLSchema.xs2013);
                return xml ?? "";
            }
            Type t = app.GetType();
            try
            {
                object ret = t.InvokeMember("GetPageContent", BindingFlags.InvokeMethod, null, app,
                    new object[] { pageId });
                string s = Convert.ToString(ret);
                if (!string.IsNullOrEmpty(s)) return s;
            }
            catch { }

            object[] args = new object[] { pageId, "", 0, 2 };
            ParameterModifier pm = new ParameterModifier(4);
            pm[1] = true;
            object ret2 = t.InvokeMember("GetPageContent", BindingFlags.InvokeMethod, null, app,
                args, new ParameterModifier[] { pm }, null, null);
            string xml2 = Convert.ToString(args[1]);
            if (string.IsNullOrEmpty(xml2)) xml2 = Convert.ToString(ret2);
            return xml2 ?? "";
        }

        private static string InvokeCreateNewPage(object app, string sectionId)
        {
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                string pageId;
                onApp.CreateNewPage(sectionId, out pageId, NewPageStyle.npsDefault);
                return pageId ?? "";
            }
            Type t = app.GetType();
            try
            {
                object ret = t.InvokeMember("CreateNewPage", BindingFlags.InvokeMethod, null, app,
                    new object[] { sectionId });
                string id = Convert.ToString(ret);
                if (!string.IsNullOrEmpty(id)) return id;
            }
            catch { }

            object[] args = new object[] { sectionId, "", 0 };
            ParameterModifier pm = new ParameterModifier(3);
            pm[1] = true;
            object ret2 = t.InvokeMember("CreateNewPage", BindingFlags.InvokeMethod, null, app,
                args, new ParameterModifier[] { pm }, null, null);
            string pageId2 = Convert.ToString(args[1]);
            if (string.IsNullOrEmpty(pageId2)) pageId2 = Convert.ToString(ret2);
            return pageId2 ?? "";
        }

        private static void InvokeUpdatePageContent(object app, string pageXml)
        {
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                onApp.UpdatePageContent(pageXml, DateTime.MinValue, XMLSchema.xs2013, true);
                return;
            }
            Type t = app.GetType();
            try
            {
                t.InvokeMember("UpdatePageContent", BindingFlags.InvokeMethod, null, app,
                    new object[] { pageXml, DateTime.MinValue, 2, false });
            }
            catch
            {
                t.InvokeMember("UpdatePageContent", BindingFlags.InvokeMethod, null, app,
                    new object[] { pageXml });
            }
        }

        internal static string InvokeGetCurrentPageId(object app)
        {
            string pageId, sectionId, notebookId;
            TryGetCurrentWindowIds(app, out pageId, out sectionId, out notebookId);
            return pageId;
        }

        private static void TryGetCurrentWindowIds(object app, out string pageId, out string sectionId, out string notebookId)
        {
            pageId = "";
            sectionId = "";
            notebookId = "";
            if (app == null) return;
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                Microsoft.Office.Interop.OneNote.Windows wins = null;
                Microsoft.Office.Interop.OneNote.Window curWin = null;
                try
                {
                    wins = onApp.Windows;
                    if (wins == null) return;
                    curWin = wins.CurrentWindow;
                    if (curWin == null) return;
                    try { pageId = curWin.CurrentPageId ?? ""; } catch { }
                    try { sectionId = curWin.CurrentSectionId ?? ""; } catch { }
                    try { notebookId = curWin.CurrentNotebookId ?? ""; } catch { }
                    return;
                }
                finally
                {
                    ReleaseCom(curWin, true);
                    ReleaseCom(wins, true);
                }
            }
            object windows = null;
            object currentWin = null;
            try
            {
                Type appType = app.GetType();
                windows = appType.InvokeMember("Windows", BindingFlags.GetProperty, null, app, null);
                if (windows == null) return;
                currentWin = windows.GetType().InvokeMember("CurrentWindow", BindingFlags.GetProperty, null, windows, null);
                if (currentWin == null) return;
                Type winType = currentWin.GetType();
                try { pageId = Convert.ToString(winType.InvokeMember("CurrentPageId", BindingFlags.GetProperty, null, currentWin, null)) ?? ""; } catch { }
                try { sectionId = Convert.ToString(winType.InvokeMember("CurrentSectionId", BindingFlags.GetProperty, null, currentWin, null)) ?? ""; } catch { }
                try { notebookId = Convert.ToString(winType.InvokeMember("CurrentNotebookId", BindingFlags.GetProperty, null, currentWin, null)) ?? ""; } catch { }
            }
            finally
            {
                ReleaseCom(currentWin, true);
                ReleaseCom(windows, true);
            }
        }

        private static string InvokeGetHierarchyParent(object app, string nodeId)
        {
            if (app == null || string.IsNullOrEmpty(nodeId)) return "";
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                string parentId;
                onApp.GetHierarchyParent(nodeId, out parentId);
                return parentId ?? "";
            }
            return "";
        }

        internal static string ExtractHierarchyNodeName(string hierarchyXml)
        {
            if (string.IsNullOrEmpty(hierarchyXml)) return "";
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(hierarchyXml);
                XmlElement root = doc.DocumentElement;
                if (root == null) return "";
                string direct = root.GetAttribute("name");
                if (!string.IsNullOrEmpty(direct)) return direct.Trim();
                foreach (XmlNode child in root.ChildNodes)
                {
                    XmlElement el = child as XmlElement;
                    if (el == null) continue;
                    string childName = el.GetAttribute("name");
                    if (!string.IsNullOrEmpty(childName)) return childName.Trim();
                }
            }
            catch { }
            return "";
        }

        private static string ResolveHierarchyNodeName(object app, string nodeId)
        {
            if (app == null || string.IsNullOrEmpty(nodeId)) return "";
            lock (_hierarchyCacheLock)
            {
                string cached;
                if (_hierarchyNameCache.TryGetValue(nodeId, out cached) && !string.IsNullOrEmpty(cached))
                    return cached;
            }
            string xml = "";
            try { xml = InvokeGetHierarchy(app, nodeId, 0); } catch { }
            string name = ExtractHierarchyNodeName(xml);
            if (!string.IsNullOrEmpty(name))
            {
                lock (_hierarchyCacheLock)
                {
                    if (_hierarchyNameCache.Count > 512) _hierarchyNameCache.Clear();
                    _hierarchyNameCache[nodeId] = name;
                }
            }
            return name;
        }

        private static void InvokeNavigateTo(object app, string targetId)
        {
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                onApp.NavigateTo(targetId, "", false);
                return;
            }
            app.GetType().InvokeMember("NavigateTo", BindingFlags.InvokeMethod, null, app,
                new object[] { targetId, "", false });
        }

        /// <summary>检测本机桌面版 OneNote 是否正在运行或可被 COM 接入。</summary>
        public static bool IsOneNoteRunning()
        {
            try
            {
                System.Diagnostics.Process[] procs = System.Diagnostics.Process.GetProcessesByName("ONENOTE");
                bool running = procs != null && procs.Length > 0;
                if (procs != null)
                    for (int i = 0; i < procs.Length; i++) try { procs[i].Dispose(); } catch { }
                return running;
            }
            catch { return false; }
        }

        /// <summary>
        /// 实时直读 OneNote 全部页面并增量导出为 Markdown 文件，同时更新 PageMap。
        /// 仅在 OneNote 正在运行时执行，避免未开 OneNote 时被强行拉起弹窗。
        /// </summary>
        public static OneNoteDirectExportResult ExportAllPages(string outDir, OneNotePageMap pageMap,
            Action<string> onProgress, CancellationToken cancel)
        {
            OneNoteDirectExportResult res = new OneNoteDirectExportResult();
            if (!IsOneNoteRunning())
            {
                res.Attempted = false;
                res.Message = "OneNote 未运行，跳过实时直读";
                return res;
            }
            if (string.IsNullOrEmpty(outDir))
            {
                res.Attempted = false;
                res.Message = "未配置笔记导出目录";
                return res;
            }

            res.Attempted = true;
            try
            {
                return RunOnSta(delegate
                {
                    object app = null;
                    try
                    {
                        app = CreateOneNoteApp();
                        if (app == null)
                        {
                            res.Message = "无法连接桌面版 OneNote COM 接口";
                            return res;
                        }

                        if (onProgress != null) onProgress("正在从 OneNote 实时读取笔记本目录…");
                        string hierarchyXml = InvokeGetHierarchy(app, "", 4);
                        if (string.IsNullOrEmpty(hierarchyXml))
                        {
                            res.Message = "OneNote 返回空目录";
                            return res;
                        }

                        List<PageMapEntry> pages = ParseHierarchyPages(hierarchyXml);
                        res.TotalPages = pages.Count;
                        if (pages.Count == 0)
                        {
                            res.Ok = true;
                            res.Message = "OneNote 中没有发现可导出的页面";
                            return res;
                        }

                        Directory.CreateDirectory(outDir);
                        UTF8Encoding utf8NoBom = new UTF8Encoding(false);

                        for (int i = 0; i < pages.Count; i++)
                        {
                            if (cancel.IsCancellationRequested)
                            {
                                res.Message = "已取消实时同步";
                                return res;
                            }

                            PageMapEntry item = pages[i];
                            string fullPath = Path.Combine(outDir, item.RelPath.Replace('/', Path.DirectorySeparatorChar));

                            // 增量跳过：PageId 相同 + LastModified 一致 + 本地文件已存在
                            PageMapEntry existing = pageMap != null ? pageMap.FindByPageId(item.PageId) : null;
                            if (existing != null &&
                                string.Equals(existing.LastModified ?? "", item.LastModified ?? "", StringComparison.Ordinal) &&
                                string.Equals(existing.RelPath ?? "", item.RelPath ?? "", StringComparison.OrdinalIgnoreCase) &&
                                File.Exists(fullPath))
                            {
                                res.SkippedPages++;
                                continue;
                            }

                            if (onProgress != null)
                                onProgress(string.Format("实时同步 ({0}/{1})：{2}", i + 1, pages.Count, item.Title));

                            try
                            {
                                string pageXml = InvokeGetPageContent(app, item.PageId);
                                string md = ConvertOneNoteXmlToMarkdown(pageXml, item.Title);
                                string dir = Path.GetDirectoryName(fullPath);
                                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                                File.WriteAllText(fullPath, md, utf8NoBom);

                                if (pageMap != null)
                                {
                                    item.Owner = existing != null && !string.IsNullOrEmpty(existing.Owner) ? existing.Owner : "onenote";
                                    pageMap.Upsert(item);
                                }
                                res.ExportedPages++;
                                if (pageMap != null && (res.ExportedPages % 50) == 0) pageMap.Save();
                            }
                            catch
                            {
                                res.FailedPages++;
                            }
                        }

                        if (pageMap != null) pageMap.Save();
                        res.Ok = true;
                        res.Message = string.Format("已从 OneNote 实时同步：更新 {0} 篇，未变化跳过 {1} 篇（共 {2} 篇）",
                            res.ExportedPages, res.SkippedPages, res.TotalPages);
                        return res;
                    }
                    finally
                    {
                        ReleaseCom(app);
                    }
                });
            }
            catch (Exception ex)
            {
                res.Ok = false;
                res.Message = "OneNote 实时读取异常：" + ex.Message;
                return res;
            }
        }

        /// <summary>
        /// 后台静默轮询专用：仅走 Connect.dll 会话内管道读取当前页标题，
        /// 绝不发起跨进程 CoCreateInstance，避免在 OneNote 启动/恢复阶段产生 COM 冲突。
        /// </summary>
        public static OneNoteCurrentPage GetCurrentPageMetaViaBridgeOnly()
        {
            BridgeResponse br = OneNoteBridge.Call(new BridgeRequest { Action = "get_current_meta" }, 140);
            if (br != null)
            {
                return new OneNoteCurrentPage
                {
                    Ok = br.Ok,
                    PageId = br.PageId,
                    SectionId = br.SectionId,
                    Notebook = br.Notebook,
                    Section = br.Section,
                    Title = br.Title,
                    LastModified = br.LastModified,
                    Error = br.Message
                };
            }
            return new OneNoteCurrentPage { Ok = false, Error = "等待 OneNote 插件就绪" };
        }

        /// <summary>轻量读取当前正在浏览的 OneNote 页面标题与 ID。</summary>
        public static OneNoteCurrentPage GetCurrentPageMeta()
        {
            if (!ComGitHolder.HasRegisteredApp)
            {
                BridgeResponse br = OneNoteBridge.Call(new BridgeRequest { Action = "get_current_meta" }, 160);
                if (br != null)
                {
                    return new OneNoteCurrentPage
                    {
                        Ok = br.Ok,
                        PageId = br.PageId,
                        SectionId = br.SectionId,
                        Notebook = br.Notebook,
                        Section = br.Section,
                        Title = br.Title,
                        LastModified = br.LastModified,
                        Error = br.Message
                    };
                }
            }
            return GetCurrentPageMetaLocal();
        }

        public static OneNoteCurrentPage GetCurrentPageMetaLocal()
        {
            OneNoteCurrentPage result = new OneNoteCurrentPage();
            if (!ComGitHolder.HasRegisteredApp && !IsOneNoteRunning())
            {
                result.Error = "OneNote 未运行";
                return result;
            }
            try
            {
                return RunOnSta(delegate
                {
                    object app = null;
                    bool relApp = false;
                    try
                    {
                        app = AcquireOneNoteApp(out relApp);
                        if (app == null) { result.Error = "无法连接 OneNote"; return result; }
                        string pageId, sectionId, notebookId;
                        TryGetCurrentWindowIds(app, out pageId, out sectionId, out notebookId);
                        string hierarchyXml = "";
                        if (string.IsNullOrEmpty(pageId))
                        {
                            try { hierarchyXml = InvokeGetHierarchy(app, "", 4); } catch { }
                            PageMapEntry viewed = FindCurrentlyViewedPage(hierarchyXml);
                            if (viewed != null)
                            {
                                pageId = viewed.PageId ?? "";
                                if (string.IsNullOrEmpty(sectionId)) sectionId = viewed.SectionId ?? "";
                            }
                        }
                        if (string.IsNullOrEmpty(pageId)) { result.Error = "未选中页面"; return result; }

                        string pageXml = "";
                        try { pageXml = InvokeGetPageContent(app, pageId); } catch { }
                        if (string.IsNullOrEmpty(sectionId))
                        {
                            try { sectionId = InvokeGetHierarchyParent(app, pageId); } catch { }
                        }
                        if (string.IsNullOrEmpty(notebookId) && !string.IsNullOrEmpty(sectionId))
                        {
                            try { notebookId = InvokeGetHierarchyParent(app, sectionId); } catch { }
                        }
                        result.PageId = pageId;
                        result.SectionId = sectionId;
                        result.Section = ResolveHierarchyNodeName(app, sectionId);
                        result.Notebook = ResolveHierarchyNodeName(app, notebookId);
                        result.Title = ExtractTitleFromPageXml(pageXml);
                        if (string.IsNullOrEmpty(result.Title)) result.Title = "未命名页面";
                        result.Ok = true;
                        return result;
                    }
                    finally
                    {
                        ReleaseCom(app, relApp);
                    }
                });
            }
            catch (Exception ex)
            {
                result.Error = ex.Message;
                return result;
            }
        }

        /// <summary>获取 OneNote 当前活动窗口正在查看的页面正文（优先走 Connect.dll 桥接）。</summary>
        public static OneNoteCurrentPage GetCurrentPage()
        {
            if (!ComGitHolder.HasRegisteredApp)
            {
                BridgeResponse br = OneNoteBridge.Call(new BridgeRequest { Action = "get_current_page" }, 220);
                if (br != null && br.Ok)
                {
                    return new OneNoteCurrentPage
                    {
                        Ok = true,
                        PageId = br.PageId,
                        SectionId = br.SectionId,
                        Notebook = br.Notebook,
                        Section = br.Section,
                        Title = br.Title,
                        LastModified = br.LastModified,
                        Markdown = br.Markdown
                    };
                }
            }
            return GetCurrentPageLocal();
        }

        public static OneNoteCurrentPage GetCurrentPageLocal()
        {
            OneNoteCurrentPage result = new OneNoteCurrentPage();
            if (!ComGitHolder.HasRegisteredApp && !IsOneNoteRunning())
            {
                result.Error = "请先打开桌面版 OneNote，再操作当前页面。";
                return result;
            }
            try
            {
                return RunOnSta(delegate
                {
                    object app = null;
                    bool relApp = false;
                    try
                    {
                        app = AcquireOneNoteApp(out relApp);
                        if (app == null) { result.Error = "无法连接桌面版 OneNote。"; return result; }
                        string pageId = InvokeGetCurrentPageId(app);
                        string hierarchyXml = "";
                        if (string.IsNullOrEmpty(pageId))
                        {
                            try { hierarchyXml = InvokeGetHierarchy(app, "", 4); } catch { }
                            PageMapEntry viewed = FindCurrentlyViewedPage(hierarchyXml);
                            if (viewed != null) pageId = viewed.PageId ?? "";
                        }
                        if (string.IsNullOrEmpty(pageId)) { result.Error = "OneNote 当前未选中任何页面。"; return result; }

                        string pageXml = InvokeGetPageContent(app, pageId);
                        if (string.IsNullOrEmpty(hierarchyXml))
                        {
                            try { hierarchyXml = InvokeGetHierarchy(app, "", 4); } catch { }
                        }
                        PageMapEntry meta = FindPageMeta(hierarchyXml, pageId);

                        result.PageId = pageId;
                        result.Title = meta != null && !string.IsNullOrEmpty(meta.Title) ? meta.Title : ExtractTitleFromPageXml(pageXml);
                        result.Notebook = meta != null ? meta.Notebook : "";
                        result.Section = meta != null ? meta.Section : "";
                        result.SectionId = meta != null ? meta.SectionId : "";
                        result.LastModified = meta != null ? meta.LastModified : "";
                        result.Markdown = ConvertOneNoteXmlToMarkdown(pageXml, result.Title);
                        result.Ok = true;
                        return result;
                    }
                    finally
                    {
                        ReleaseCom(app, relApp);
                    }
                });
            }
            catch (Exception ex)
            {
                result.Error = "读取当前 OneNote 页面失败：" + ex.Message;
                return result;
            }
        }

        /// <summary>实测早绑定 IApplicationCOM.GetHierarchy 是否可用（供环境自检做真实能力探测）。</summary>
        public static bool ProbeComGetHierarchy(out string error)
        {
            error = "";
            try
            {
                string err = "";
                bool ok = false;
                Thread t = new Thread(delegate()
                {
                    object app = null;
                    bool relApp = false;
                    try
                    {
                        app = AcquireOneNoteApp(out relApp);
                        if (app == null) { err = "无法连接 OneNote COM"; return; }
                        string xml = InvokeGetHierarchy(app, "", 2);
                        if (string.IsNullOrEmpty(xml)) { err = "GetHierarchy 返回空内容"; return; }
                        ok = true;
                    }
                    catch (Exception ex)
                    {
                        Exception cause = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                        err = cause.Message;
                    }
                    finally { ReleaseCom(app, relApp); }
                });
                t.SetApartmentState(ApartmentState.STA);
                t.IsBackground = true;
                t.Start();
                if (!t.Join(2500))
                {
                    error = "OneNote COM GetHierarchy 探测超时 (2.5s)";
                    return false;
                }
                error = err;
                return ok;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        public static bool NavigateToPageLocal(string pageId, string title, string notebook, string section, out string error)
        {
            error = "";
            try
            {
                string err = "";
                bool ok = RunOnSta(delegate
                {
                    object app = null;
                    bool relApp = false;
                    try
                    {
                        app = AcquireOneNoteApp(out relApp);
                        if (app == null) { err = "无法连接 OneNote"; return false; }
                        string targetId = pageId ?? "";
                        if (!string.IsNullOrEmpty(targetId))
                        {
                            try
                            {
                                InvokeNavigateTo(app, targetId);
                                return true;
                            }
                            catch { targetId = ""; }
                        }
                        if (string.IsNullOrEmpty(targetId))
                        {
                            string hierarchy = InvokeGetHierarchy(app, "", 4);
                            SourceInfo probe = new SourceInfo
                            {
                                PageId = pageId,
                                PageHint = title,
                                RawTitle = title,
                                Notebook = notebook,
                                Section = section
                            };
                            targetId = OneNotePageLocator.FindPageId(hierarchy, probe);
                        }
                        if (string.IsNullOrEmpty(targetId)) { err = "未在 OneNote 笔记本中匹配到对应页面或分区"; return false; }
                        InvokeNavigateTo(app, targetId);
                        return true;
                    }
                    catch (Exception ex)
                    {
                        Exception cause = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                        err = cause.Message;
                        return false;
                    }
                    finally { ReleaseCom(app, relApp); }
                });
                error = err;
                return ok;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        /// <summary>列出 OneNote 中所有可写入的分区。</summary>
        public static List<OneNoteSectionItem> ListSections()
        {
            List<OneNoteSectionItem> list = new List<OneNoteSectionItem>();
            if (!IsOneNoteRunning()) return list;
            try
            {
                return RunOnSta(delegate
                {
                    object app = null;
                    try
                    {
                        app = CreateOneNoteApp();
                        if (app == null) return list;
                        string xml = InvokeGetHierarchy(app, "", 3); // hsSections = 3
                        return ParseHierarchySections(xml);
                    }
                    finally { ReleaseCom(app); }
                });
            }
            catch { return list; }
        }

        /// <summary>
        /// 将 Markdown 保存或更新为 OneNote 页面。
        /// 冲突保护：若提供了 boundPageId 与 lastSyncedModified，先检查 OneNote 侧最新修改时间；
        /// 若发现 OneNote 页面曾被手工修改，绝不覆盖原页，而是在目标分区新建带时间戳的冲突副本页。
        /// </summary>
        public static OneNoteWriteResult SaveMarkdownToOneNote(string sectionId, string title, string markdown,
            string baseDir, string boundPageId, string lastSyncedModified)
        {
            OneNoteWriteResult res = new OneNoteWriteResult();
            if (!IsOneNoteRunning())
            {
                res.Message = "请先打开桌面版 OneNote，再保存为 OneNote 页面。";
                return res;
            }
            if (string.IsNullOrEmpty(sectionId) && string.IsNullOrEmpty(boundPageId))
            {
                res.Message = "请先选择目标 OneNote 分区。";
                return res;
            }

            MarkdownConversionResult converted = MarkdownToHtml.ConvertWithReport(markdown ?? "", baseDir);
            res.Warnings = converted.Warnings;

            string effectiveTitle = string.IsNullOrWhiteSpace(title) ? InferTitleFromMarkdown(markdown) : title.Trim();
            if (string.IsNullOrWhiteSpace(effectiveTitle)) effectiveTitle = "未命名 Markdown 笔记";

            try
            {
                return RunOnSta(delegate
                {
                    object app = null;
                    try
                    {
                        app = CreateOneNoteApp();
                        if (app == null) { res.Message = "无法连接桌面版 OneNote。"; return res; }

                        string targetPageId = boundPageId;
                        bool createNew = string.IsNullOrEmpty(targetPageId);

                        // 冲突检测
                        if (!createNew)
                        {
                            string hierarchyXml = "";
                            try { hierarchyXml = InvokeGetHierarchy(app, targetPageId, 0); } catch { }
                            PageMapEntry live = FindPageMeta(hierarchyXml, targetPageId);
                            if (live == null)
                            {
                                // 原页面已被删除，改为新建
                                createNew = true;
                            }
                            else if (!string.IsNullOrEmpty(lastSyncedModified) &&
                                     !string.IsNullOrEmpty(live.LastModified) &&
                                     !string.Equals(live.LastModified, lastSyncedModified, StringComparison.Ordinal))
                            {
                                // OneNote 侧已被修改 -> 绝不覆盖，强制新建冲突副本
                                res.CreatedConflictCopy = true;
                                effectiveTitle = effectiveTitle + "（Markdown 冲突副本 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm") + "）";
                                createNew = true;
                            }
                        }

                        if (createNew)
                        {
                            if (string.IsNullOrEmpty(sectionId))
                            {
                                res.Message = "原页面不可用或发生冲突，但未指定目标分区，无法创建新页面。";
                                return res;
                            }
                            targetPageId = InvokeCreateNewPage(app, sectionId);
                            if (string.IsNullOrEmpty(targetPageId))
                            {
                                res.Message = "在 OneNote 中创建新页面失败。";
                                return res;
                            }
                        }

                        string pageXml = BuildOneNotePageXml(targetPageId, effectiveTitle, markdown ?? "", baseDir);
                        InvokeUpdatePageContent(app, pageXml);

                        // 回读最新的 lastModifiedTime 供后续冲突检测
                        string updatedMod = "";
                        try
                        {
                            string h = InvokeGetHierarchy(app, targetPageId, 0);
                            PageMapEntry after = FindPageMeta(h, targetPageId);
                            if (after != null) updatedMod = after.LastModified;
                        }
                        catch { }

                        res.Ok = true;
                        res.PageId = targetPageId;
                        res.SectionId = sectionId;
                        res.Title = effectiveTitle;
                        res.LastModified = updatedMod;
                        res.Message = res.CreatedConflictCopy
                            ? "检测到原 OneNote 页面已被修改，已另存为冲突副本《" + effectiveTitle + "》，原页面未改动。"
                            : (createNew ? "已在 OneNote 中新建页面《" + effectiveTitle + "》。" : "已更新 OneNote 页面《" + effectiveTitle + "》。");
                        return res;
                    }
                    finally { ReleaseCom(app); }
                });
            }
            catch (Exception ex)
            {
                Exception cause = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                res.Ok = false;
                res.Message = "写入 OneNote 页面失败：" + cause.Message;
                return res;
            }
        }

        // ---- 纯逻辑 XML 解析与构造（可脱离 OneNote 单元测试）----

        public static List<OneNoteSectionItem> ParseHierarchySections(string hierarchyXml)
        {
            List<OneNoteSectionItem> list = new List<OneNoteSectionItem>();
            if (string.IsNullOrEmpty(hierarchyXml)) return list;
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(hierarchyXml);
                XmlNodeList nodes = doc.GetElementsByTagName("*");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement e = nodes[i] as XmlElement;
                    if (e == null || e.LocalName != "Section") continue;
                    if (IsInRecycleBin(e)) continue;
                    string id = e.GetAttribute("ID");
                    string name = e.GetAttribute("name");
                    if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(name)) continue;
                    list.Add(new OneNoteSectionItem
                    {
                        Notebook = FindAncestorName(e, "Notebook"),
                        Section = name,
                        SectionId = id
                    });
                }
            }
            catch { }
            return list;
        }

        public static List<PageMapEntry> ParseHierarchyPages(string hierarchyXml)
        {
            List<PageMapEntry> list = new List<PageMapEntry>();
            if (string.IsNullOrEmpty(hierarchyXml)) return list;
            HashSet<string> usedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(hierarchyXml);
                XmlNodeList nodes = doc.GetElementsByTagName("*");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement e = nodes[i] as XmlElement;
                    if (e == null || e.LocalName != "Page") continue;
                    if (IsInRecycleBin(e)) continue;

                    string pageId = e.GetAttribute("ID");
                    string title = e.GetAttribute("name");
                    if (string.IsNullOrEmpty(pageId)) continue;
                    if (string.IsNullOrEmpty(title)) title = "未命名页面";

                    string notebook = FindAncestorName(e, "Notebook");
                    string section = FindAncestorName(e, "Section");
                    string sectionId = FindAncestorAttr(e, "Section", "ID");
                    string lastMod = e.GetAttribute("lastModifiedTime");

                    string safeNb = SanitizeFileName(string.IsNullOrEmpty(notebook) ? "默认笔记本" : notebook);
                    string safeSec = SanitizeFileName(string.IsNullOrEmpty(section) ? "默认分区" : section);
                    string safeTitle = SanitizeFileName(title);
                    string rel = safeNb + "/" + safeSec + "/" + safeTitle + ".md";
                    int dup = 2;
                    while (!usedPaths.Add(rel))
                    {
                        rel = safeNb + "/" + safeSec + "/" + safeTitle + " (" + dup + ").md";
                        dup++;
                    }

                    list.Add(new PageMapEntry
                    {
                        RelPath = rel,
                        PageId = pageId,
                        SectionId = sectionId,
                        Notebook = notebook,
                        Section = section,
                        Title = title,
                        LastModified = lastMod,
                        Owner = "onenote"
                    });
                }
            }
            catch { }
            return list;
        }

        public static PageMapEntry FindCurrentlyViewedPage(string hierarchyXml)
        {
            if (string.IsNullOrEmpty(hierarchyXml)) return null;
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(hierarchyXml);
                XmlNodeList nodes = doc.GetElementsByTagName("*");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement e = nodes[i] as XmlElement;
                    if (e == null || e.LocalName != "Page") continue;
                    if (IsInRecycleBin(e)) continue;
                    if (!string.Equals(e.GetAttribute("isCurrentlyViewed"), "true", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string pageId = e.GetAttribute("ID");
                    if (string.IsNullOrEmpty(pageId)) continue;
                    string title = e.GetAttribute("name");
                    if (string.IsNullOrEmpty(title)) title = "未命名页面";
                    return new PageMapEntry
                    {
                        PageId = pageId,
                        Title = title,
                        Section = FindAncestorName(e, "Section"),
                        SectionId = FindAncestorAttr(e, "Section", "ID"),
                        Notebook = FindAncestorName(e, "Notebook"),
                        LastModified = e.GetAttribute("lastModifiedTime"),
                        Owner = "onenote"
                    };
                }
            }
            catch { }
            return null;
        }

        private static PageMapEntry FindPageMeta(string hierarchyXml, string pageId)
        {
            if (string.IsNullOrEmpty(hierarchyXml) || string.IsNullOrEmpty(pageId)) return null;
            List<PageMapEntry> all = ParseHierarchyPages(hierarchyXml);
            for (int i = 0; i < all.Count; i++)
                if (string.Equals(all[i].PageId, pageId, StringComparison.OrdinalIgnoreCase))
                    return all[i];
            return null;
        }

        private static string ExtractTitleFromPageXml(string pageXml)
        {
            if (string.IsNullOrEmpty(pageXml)) return "";
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(pageXml);
                XmlNodeList titles = doc.GetElementsByTagName("*");
                for (int i = 0; i < titles.Count; i++)
                {
                    XmlElement e = titles[i] as XmlElement;
                    if (e != null && e.LocalName == "Title")
                    {
                        string t = StripHtmlTags(e.InnerText).Trim();
                        if (!string.IsNullOrEmpty(t)) return t;
                    }
                }
            }
            catch { }
            return "";
        }

        /// <summary>将 OneNote Page XML 转为干净的 Markdown 文本。</summary>
        public static string ConvertOneNoteXmlToMarkdown(string pageXml, string fallbackTitle)
        {
            StringBuilder sb = new StringBuilder();
            if (string.IsNullOrEmpty(pageXml))
            {
                if (!string.IsNullOrEmpty(fallbackTitle)) sb.Append("# ").Append(fallbackTitle).Append("\n");
                return sb.ToString();
            }

            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(pageXml);

                string title = fallbackTitle ?? "";
                XmlElement root = doc.DocumentElement;
                if (root != null && string.IsNullOrEmpty(title))
                    title = root.GetAttribute("name");
                if (!string.IsNullOrEmpty(title))
                    sb.Append("# ").Append(title.Trim()).Append("\n\n");

                XmlNodeList nodes = doc.GetElementsByTagName("*");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement e = nodes[i] as XmlElement;
                    if (e == null) continue;
                    if (e.LocalName == "Outline")
                    {
                        WalkOutlineElement(e, sb, 0);
                        sb.Append("\n");
                    }
                }
            }
            catch
            {
                if (!string.IsNullOrEmpty(fallbackTitle)) sb.Append("# ").Append(fallbackTitle).Append("\n");
            }
            return Regex.Replace(sb.ToString(), @"\n{3,}", "\n\n").Trim() + "\n";
        }

        private static void WalkOutlineElement(XmlElement container, StringBuilder sb, int depth)
        {
            for (XmlNode n = container.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement e = n as XmlElement;
                if (e == null) continue;
                if (e.LocalName == "OEChildren")
                {
                    WalkOutlineElement(e, sb, depth);
                }
                else if (e.LocalName == "OE")
                {
                    bool isList = false;
                    bool isOrdered = false;
                    for (XmlNode c = e.FirstChild; c != null; c = c.NextSibling)
                    {
                        XmlElement ce = c as XmlElement;
                        if (ce == null) continue;
                        if (ce.LocalName == "List")
                        {
                            isList = true;
                            for (XmlNode lc = ce.FirstChild; lc != null; lc = lc.NextSibling)
                                if (lc is XmlElement && ((XmlElement)lc).LocalName == "Number") isOrdered = true;
                        }
                        else if (ce.LocalName == "T")
                        {
                            string text = HtmlFragmentToMarkdown(ce.InnerText);
                            if (!string.IsNullOrWhiteSpace(text))
                            {
                                string indent = depth > 0 ? new string(' ', depth * 2) : "";
                                if (isList) sb.Append(indent).Append(isOrdered ? "1. " : "- ").Append(text).Append("\n");
                                else sb.Append(indent).Append(text).Append("\n");
                            }
                        }
                        else if (ce.LocalName == "Table")
                        {
                            AppendOneNoteTable(ce, sb);
                        }
                        else if (ce.LocalName == "OEChildren")
                        {
                            WalkOutlineElement(ce, sb, depth + 1);
                        }
                    }
                }
            }
        }

        private static void AppendOneNoteTable(XmlElement table, StringBuilder sb)
        {
            List<List<string>> rows = new List<List<string>>();
            for (XmlNode n = table.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement rowEl = n as XmlElement;
                if (rowEl == null || rowEl.LocalName != "Row") continue;
                List<string> cells = new List<string>();
                for (XmlNode cn = rowEl.FirstChild; cn != null; cn = cn.NextSibling)
                {
                    XmlElement cellEl = cn as XmlElement;
                    if (cellEl == null || cellEl.LocalName != "Cell") continue;
                    string txt = System.Net.WebUtility.HtmlDecode(StripHtmlTags(cellEl.InnerText))
                        .Replace('\u00A0', ' ').Replace("\r", " ").Replace("\n", " ").Replace("|", "\\|").Trim();
                    txt = Regex.Replace(txt, @"\s{2,}", " ");
                    cells.Add(txt);
                }
                if (cells.Count > 0) rows.Add(cells);
            }
            if (rows.Count == 0) return;
            int cols = 0;
            for (int i = 0; i < rows.Count; i++) if (rows[i].Count > cols) cols = rows[i].Count;
            sb.Append("\n");
            for (int r = 0; r < rows.Count; r++)
            {
                sb.Append("|");
                for (int c = 0; c < cols; c++)
                    sb.Append(" ").Append(c < rows[r].Count ? rows[r][c] : "").Append(" |");
                sb.Append("\n");
                if (r == 0)
                {
                    sb.Append("|");
                    for (int c = 0; c < cols; c++) sb.Append(" --- |");
                    sb.Append("\n");
                }
            }
            sb.Append("\n");
        }

        private static string HtmlFragmentToMarkdown(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";
            string s = html;
            s = Regex.Replace(s, @"<br\s*/?>", "\n", RegexOptions.IgnoreCase);
            s = Regex.Replace(s, @"<a\s+[^>]*href=[""']([^""']+)[""'][^>]*>(.*?)</a>", "[$2]($1)", RegexOptions.IgnoreCase | RegexOptions.Singleline);
            s = Regex.Replace(s, @"<(?:b|strong)\b[^>]*>(.*?)</(?:b|strong)>", "**$1**", RegexOptions.IgnoreCase | RegexOptions.Singleline);
            s = Regex.Replace(s, @"<(?:i|em)\b[^>]*>(.*?)</(?:i|em)>", "*$1*", RegexOptions.IgnoreCase | RegexOptions.Singleline);
            s = StripHtmlTags(s);
            return System.Net.WebUtility.HtmlDecode(s).Trim();
        }

        private static string StripHtmlTags(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return Regex.Replace(s, @"<[^>]+>", "");
        }

        /// <summary>将 Markdown 构造为 OneNote 2013 Page XML（支持标题、列表、嵌套、表格、代码块与本地图片）。</summary>
        public static string BuildOneNotePageXml(string pageId, string title, string markdown, string baseDir)
        {
            StringBuilder xml = new StringBuilder();
            xml.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>\n");
            xml.Append("<one:Page xmlns:one=\"").Append(OneNoteNs).Append("\" ID=\"").Append(EscapeXmlAttr(pageId)).Append("\">\n");
            xml.Append("  <one:Title><one:OE><one:T><![CDATA[").Append(EscapeCdata(title)).Append("]]></one:T></one:OE></one:Title>\n");
            xml.Append("  <one:Outline><one:OEChildren>\n");

            string[] lines = (markdown ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            bool inCode = false;
            StringBuilder codeBuf = new StringBuilder();

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                Match fence = Regex.Match(line, @"^\s*(```+|~~~+)(.*)$");
                if (inCode)
                {
                    if (fence.Success)
                    {
                        AppendCodeBlockOe(xml, codeBuf.ToString().TrimEnd('\n'));
                        codeBuf.Length = 0;
                        inCode = false;
                    }
                    else codeBuf.Append(line).Append('\n');
                    continue;
                }
                if (fence.Success)
                {
                    inCode = true;
                    continue;
                }

                if (string.IsNullOrWhiteSpace(line)) continue;

                // 独立图片行 ![alt](path)
                Match img = Regex.Match(line.Trim(), @"^!\[([^\]]*)\]\(([^)]+)\)$");
                if (img.Success)
                {
                    if (TryAppendImageOe(xml, img.Groups[2].Value.Trim(), baseDir))
                        continue;
                }

                // 表格
                if (line.IndexOf('|') >= 0 && i + 1 < lines.Length && MarkdownToHtml.IsTableSeparatorLine(lines[i + 1]))
                {
                    List<List<string>> rows = new List<List<string>>();
                    rows.Add(MarkdownToHtml.SplitTableCells(line));
                    i++;
                    while (i + 1 < lines.Length && lines[i + 1].IndexOf('|') >= 0 && !string.IsNullOrWhiteSpace(lines[i + 1]))
                        rows.Add(MarkdownToHtml.SplitTableCells(lines[++i]));
                    AppendTableOe(xml, rows);
                    continue;
                }

                // 标题
                Match heading = Regex.Match(line, @"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$");
                if (heading.Success)
                {
                    int lvl = heading.Groups[1].Length;
                    int pt = lvl == 1 ? 16 : (lvl == 2 ? 14 : (lvl == 3 ? 12 : 11));
                    string html = "<span style=\"font-size:" + pt + "pt;font-weight:bold;color:#4A0F6B\">" +
                        MarkdownToHtml.InlineToHtml(heading.Groups[2].Value) + "</span>";
                    xml.Append("    <one:OE><one:T><![CDATA[").Append(EscapeCdata(html)).Append("]]></one:T></one:OE>\n");
                    continue;
                }

                // 引用
                Match quote = Regex.Match(line, @"^\s{0,3}>\s?(.*)$");
                if (quote.Success)
                {
                    string html = "<span style=\"color:#55555F;font-style:italic\">│ " +
                        MarkdownToHtml.InlineToHtml(quote.Groups[1].Value) + "</span>";
                    xml.Append("    <one:OE><one:T><![CDATA[").Append(EscapeCdata(html)).Append("]]></one:T></one:OE>\n");
                    continue;
                }

                // 列表（保留缩进层级）
                Match listItem = Regex.Match(line, @"^(\s*)(?:([-+*])|(\d+)[.)])\s+(.+)$");
                if (listItem.Success)
                {
                    int spaces = listItem.Groups[1].Value.Replace("\t", "  ").Length;
                    int level = spaces / 2;
                    string prefix = level > 0 ? new string('\u00A0', level * 4) : "";
                    string body = Regex.Replace(listItem.Groups[4].Value, @"^\[([ xX])\]\s*",
                        delegate(Match m) { return m.Groups[1].Value.Trim().Length == 0 ? "☐ " : "☑ "; });
                    bool ordered = listItem.Groups[3].Success;
                    string bullet = ordered ? (listItem.Groups[3].Value + ". ") : "• ";
                    string html = prefix + bullet + MarkdownToHtml.InlineToHtml(body);
                    xml.Append("    <one:OE><one:T><![CDATA[").Append(EscapeCdata(html)).Append("]]></one:T></one:OE>\n");
                    continue;
                }

                // 普通段落
                xml.Append("    <one:OE><one:T><![CDATA[")
                    .Append(EscapeCdata(MarkdownToHtml.InlineToHtml(line)))
                    .Append("]]></one:T></one:OE>\n");
            }

            if (inCode && codeBuf.Length > 0)
                AppendCodeBlockOe(xml, codeBuf.ToString().TrimEnd('\n'));

            xml.Append("  </one:OEChildren></one:Outline>\n");
            xml.Append("</one:Page>");
            return xml.ToString();
        }

        private static void AppendCodeBlockOe(StringBuilder xml, string code)
        {
            string encoded = System.Net.WebUtility.HtmlEncode(code).Replace("\n", "<br/>").Replace(" ", "&nbsp;");
            string html = "<span style=\"font-family:Consolas,monospace;font-size:10pt;background:#F4F4F6\">" + encoded + "</span>";
            xml.Append("    <one:OE><one:T><![CDATA[").Append(EscapeCdata(html)).Append("]]></one:T></one:OE>\n");
        }

        private static void AppendTableOe(StringBuilder xml, List<List<string>> rows)
        {
            if (rows.Count == 0) return;
            int cols = rows[0].Count;
            xml.Append("    <one:OE><one:Table bordersVisible=\"true\">\n");
            xml.Append("      <one:Columns>");
            for (int c = 0; c < cols; c++) xml.Append("<one:Column index=\"").Append(c).Append("\" width=\"120\" />");
            xml.Append("</one:Columns>\n");
            for (int r = 0; r < rows.Count; r++)
            {
                xml.Append("      <one:Row>");
                for (int c = 0; c < cols; c++)
                {
                    string cell = c < rows[r].Count ? rows[r][c] : "";
                    string html = r == 0 ? ("<strong>" + MarkdownToHtml.InlineToHtml(cell) + "</strong>") : MarkdownToHtml.InlineToHtml(cell);
                    xml.Append("<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[")
                        .Append(EscapeCdata(html))
                        .Append("]]></one:T></one:OE></one:OEChildren></one:Cell>");
                }
                xml.Append("</one:Row>\n");
            }
            xml.Append("    </one:Table></one:OE>\n");
        }

        private static bool TryAppendImageOe(StringBuilder xml, string src, string baseDir)
        {
            string resolved = MarkdownToHtml.ResolveLocalImagePath(src, baseDir);
            if (string.IsNullOrEmpty(resolved) || !File.Exists(resolved)) return false;
            try
            {
                FileInfo fi = new FileInfo(resolved);
                if (fi.Length > 10 * 1024 * 1024) return false;
                byte[] bytes = File.ReadAllBytes(resolved);
                string ext = Path.GetExtension(resolved).TrimStart('.').ToLowerInvariant();
                if (ext == "jpeg") ext = "jpg";
                if (ext != "png" && ext != "jpg" && ext != "gif" && ext != "bmp") ext = "png";
                xml.Append("    <one:OE><one:Image format=\"").Append(ext).Append("\"><one:Data>")
                    .Append(Convert.ToBase64String(bytes))
                    .Append("</one:Data></one:Image></one:OE>\n");
                return true;
            }
            catch { return false; }
        }

        public static string InferTitleFromMarkdown(string markdown)
        {
            if (string.IsNullOrWhiteSpace(markdown)) return "";
            string[] lines = markdown.Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                Match m = Regex.Match(lines[i], @"^\s*#{1,3}\s+(.+?)\s*#*\s*$");
                if (m.Success) return m.Groups[1].Value.Trim();
            }
            for (int i = 0; i < lines.Length; i++)
            {
                string t = lines[i].Trim();
                if (t.Length > 0) return t.Length > 40 ? t.Substring(0, 40) : t;
            }
            return "";
        }

        private static bool IsInRecycleBin(XmlElement e)
        {
            for (XmlNode p = e; p != null; p = p.ParentNode)
            {
                XmlElement pe = p as XmlElement;
                if (pe != null && string.Equals(pe.GetAttribute("isInRecycleBin"), "true", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        private static string FindAncestorName(XmlElement e, string localName)
        {
            return FindAncestorAttr(e, localName, "name");
        }

        private static string FindAncestorAttr(XmlElement e, string localName, string attr)
        {
            for (XmlNode p = e.ParentNode; p != null; p = p.ParentNode)
            {
                XmlElement pe = p as XmlElement;
                if (pe != null && pe.LocalName == localName)
                    return pe.GetAttribute(attr);
            }
            return "";
        }

        private static string SanitizeFileName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "untitled";
            char[] invalid = Path.GetInvalidFileNameChars();
            StringBuilder sb = new StringBuilder(name.Length);
            for (int i = 0; i < name.Length; i++)
            {
                char c = name[i];
                bool bad = false;
                for (int j = 0; j < invalid.Length; j++) if (c == invalid[j]) { bad = true; break; }
                sb.Append(bad ? '_' : c);
            }
            string s = sb.ToString().Trim().TrimEnd('.');
            return string.IsNullOrEmpty(s) ? "untitled" : s;
        }

        private static string EscapeXmlAttr(string s)
        {
            return System.Net.WebUtility.HtmlEncode(s ?? "");
        }

        private static string EscapeCdata(string s)
        {
            return (s ?? "").Replace("]]>", "]]]]><![CDATA[>");
        }
    }
}
