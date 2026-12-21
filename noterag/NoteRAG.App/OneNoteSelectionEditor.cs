using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using Microsoft.Office.Interop.OneNote;

namespace NoteRAG.App
{
    public enum CalloutKind
    {
        Quote = 0,
        Info = 1,
        Warning = 2,
        Danger = 3,
        Success = 4
    }

    public class SelectionContext
    {
        public bool Ok;
        public string PageId;
        public string PageXml;
        public string CursorObjectId;
        public List<string> SelectedObjectIds = new List<string>();
        public bool IsSingleCursor;
        public string CurrentLineRawText;
        public string SelectedRawText;
        public string Error;
    }

    /// <summary>
    /// OneNote 原地选区读取与原生元素（标题 QuickStyle、原生列表、原生待办 Tag、
    /// Notion 风格代码框/引用/Callout 提示框、GFM 表格、页内目录、合并断行）构造与写回服务。
    /// 优先复用 Connect.dll 在 OnConnection 注入的活实例（ComGitHolder），彻底消除跨进程连接失败。
    /// </summary>
    public static class OneNoteSelectionEditor
    {
        private const uint CLSCTX_LOCAL_SERVER = 4;
        private const string OneNoteClsid = "DC67E480-C3CB-49F8-8232-60B0C2056C8E";
        // ★ 必须严格对齐 OneNote 2013/2024 官方 XSD (0336.OneNoteApplication_2013.xsd)
        public const string OneNoteNs = "http://schemas.microsoft.com/office/onenote/2013/onenote";

        [DllImport("ole32.dll", PreserveSig = true)]
        private static extern int CoCreateInstance(ref Guid rclsid, IntPtr pUnkOuter, uint dwClsContext,
            ref Guid riid, out IntPtr ppv);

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
            return OneNoteComService.AcquireOneNoteApp(out shouldRelease);
        }

        private static void ReleaseCom(object obj, bool allowRelease)
        {
            if (allowRelease && obj != null && Marshal.IsComObject(obj))
                try { Marshal.ReleaseComObject(obj); } catch { }
        }

        internal static string InvokeGetPageContent(object app, string pageId, int pageInfo)
        {
            Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
            if (onApp != null)
            {
                string xml;
                onApp.GetPageContent(pageId, out xml, (PageInfo)pageInfo, XMLSchema.xs2013);
                return xml ?? "";
            }
            Type t = app.GetType();
            object[] args = new object[] { pageId, "", pageInfo, 2 }; // xs2013 = 2
            ParameterModifier pm = new ParameterModifier(4);
            pm[1] = true;
            try
            {
                object ret = t.InvokeMember("GetPageContent", BindingFlags.InvokeMethod, null, app,
                    args, new ParameterModifier[] { pm }, null, null);
                string xml = Convert.ToString(args[1]);
                if (string.IsNullOrEmpty(xml)) xml = Convert.ToString(ret);
                return xml ?? "";
            }
            catch
            {
                object ret = t.InvokeMember("GetPageContent", BindingFlags.InvokeMethod, null, app,
                    new object[] { pageId });
                return Convert.ToString(ret) ?? "";
            }
        }

        internal static void InvokeUpdatePageContent(object app, string pageXml)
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
                    new object[] { pageXml, DateTime.MinValue, 2, true }); // force = true
            }
            catch
            {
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
        }

        internal static string TryGetObjectHyperlink(object app, string pageId, string objectId)
        {
            if (app == null || string.IsNullOrEmpty(pageId) || string.IsNullOrEmpty(objectId)) return "";
            try
            {
                Microsoft.Office.Interop.OneNote.IApplicationCOM onApp = app as Microsoft.Office.Interop.OneNote.IApplicationCOM;
                if (onApp != null)
                {
                    string hlink;
                    onApp.GetHyperlinkToObject(pageId, objectId, out hlink);
                    return hlink ?? "";
                }
                Type t = app.GetType();
                object[] args = new object[] { pageId, objectId, "" };
                ParameterModifier pm = new ParameterModifier(3);
                pm[2] = true;
                object ret = t.InvokeMember("GetHyperlinkToObject", BindingFlags.InvokeMethod, null, app,
                    args, new ParameterModifier[] { pm }, null, null);
                string link = Convert.ToString(args[2]);
                if (string.IsNullOrEmpty(link)) link = Convert.ToString(ret);
                return link ?? "";
            }
            catch { return ""; }
        }

        /// <summary>获取 OneNote 当前活动页面及光标/选区上下文（piSelection = 2）；若页面暂无光标也会返回有效 PageXml 以便在末尾追加。</summary>
        public static SelectionContext ReadSelectionContext()
        {
            SelectionContext ctx = new SelectionContext();
            if (!ComGitHolder.HasRegisteredApp && !OneNoteComService.IsOneNoteRunning())
            {
                ctx.Error = "桌面版 OneNote 未运行";
                return ctx;
            }
            try
            {
                return RunOnSta(delegate
                {
                    object app = null;
                    bool releaseApp = false;
                    try
                    {
                        app = AcquireOneNoteApp(out releaseApp);
                        if (app == null) { ctx.Error = "无法连接 OneNote"; return ctx; }
                        string pageId = OneNoteComService.InvokeGetCurrentPageId(app);
                        if (string.IsNullOrEmpty(pageId)) { ctx.Error = "当前未打开页面"; return ctx; }

                        string xml = InvokeGetPageContent(app, pageId, 2); // piSelection = 2
                        ctx = ParseSelectionFromXml(pageId, xml);
                        return ctx;
                    }
                    finally
                    {
                        ReleaseCom(app, releaseApp);
                    }
                });
            }
            catch (Exception ex)
            {
                Exception cause = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                ctx.Error = cause.Message;
                return ctx;
            }
        }

        /// <summary>将修改后的完整 Page XML 写回 OneNote。</summary>
        public static bool UpdatePageXml(string pageXml, out string error)
        {
            error = "";
            if (string.IsNullOrEmpty(pageXml)) { error = "页面 XML 为空"; return false; }
            try
            {
                string err = "";
                bool ok = RunOnSta(delegate
                {
                    object app = null;
                    bool releaseApp = false;
                    try
                    {
                        app = AcquireOneNoteApp(out releaseApp);
                        if (app == null) { err = "无法连接 OneNote"; return false; }
                        InvokeUpdatePageContent(app, pageXml);
                        return true;
                    }
                    catch (Exception ex)
                    {
                        Exception cause = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                        err = cause.Message;
                        try
                        {
                            string logPath = Path.Combine(Path.GetTempPath(), "NoteRAG-update-error.log");
                            File.WriteAllText(logPath,
                                DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " | " + cause.GetType().FullName + ": " + cause.Message +
                                "\r\n--- XML (" + pageXml.Length + " chars) ---\r\n" + pageXml);
                        }
                        catch { }
                        return false;
                    }
                    finally { ReleaseCom(app, releaseApp); }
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

        // ---- 纯逻辑 XML 解析与原地构造（可脱离 OneNote 单元测试）----

        public static SelectionContext ParseSelectionFromXml(string pageId, string pageXml)
        {
            SelectionContext ctx = new SelectionContext { PageId = pageId, PageXml = pageXml };
            if (string.IsNullOrEmpty(pageXml)) { ctx.Error = "页面内容为空"; return ctx; }

            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(pageXml);

                XmlNodeList nodes = doc.GetElementsByTagName("*");
                StringBuilder selText = new StringBuilder();
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement el = nodes[i] as XmlElement;
                    if (el == null || el.LocalName != "OE") continue;
                    if (HasAncestor(el, "Title")) continue;

                    // 仅收集叶子选区段落（若父 OE 因嵌套子列表而标了 selected="partial"，避免重复计入父级）
                    bool hasSelectedChildOe = HasSelectedDescendantOe(el);
                    string sel = el.GetAttribute("selected");
                    bool hasSelectedT = HasSelectedTextRun(el);
                    if (!hasSelectedChildOe && (sel == "all" || sel == "partial" || hasSelectedT))
                    {
                        string oid = el.GetAttribute("objectID");
                        if (!string.IsNullOrEmpty(oid)) ctx.SelectedObjectIds.Add(oid);
                        string lineText = ExtractPlainTextFromOe(el);
                        if (selText.Length > 0) selText.Append("\n");
                        selText.Append(lineText);
                    }
                }

                if (ctx.SelectedObjectIds.Count == 1)
                {
                    ctx.CursorObjectId = ctx.SelectedObjectIds[0];
                    ctx.CurrentLineRawText = selText.ToString();
                    ctx.SelectedRawText = ctx.CurrentLineRawText;
                    ctx.IsSingleCursor = IsCaretOnlyInOe(doc, ctx.CursorObjectId);
                    ctx.Ok = true;
                }
                else if (ctx.SelectedObjectIds.Count > 1)
                {
                    ctx.CursorObjectId = ctx.SelectedObjectIds[0];
                    ctx.SelectedRawText = selText.ToString();
                    ctx.IsSingleCursor = false;
                    ctx.Ok = true;
                }
                else
                {
                    ctx.Error = "未检测到正文光标或选区";
                }
            }
            catch (Exception ex)
            {
                ctx.Error = "解析页面 XML 失败：" + ex.Message;
            }
            return ctx;
        }

        /// <summary>
        /// 用生成的原生 OneNote OE XML 片段替换页面中的指定段落；
        /// 若 targetObjectIds 为空或未命中，则智能追加到页面主体 Outline 末尾，确保一键插入 100% 成功。
        /// 同时清除旧的 selected 属性并在新空行注入 selected="all" 锚点，让光标自动落在新行。
        /// </summary>
        public static string ReplaceOesWithElements(string pageXml, List<string> targetObjectIds,
            List<string> replacementOeXmls, bool appendTrailingBlankLine, bool ensureTodoTagDef, int headingLevelIfAny)
        {
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            doc.LoadXml(pageXml);
            XmlElement root = doc.DocumentElement;
            if (root == null) return pageXml;
            string ns = string.IsNullOrEmpty(root.NamespaceURI) ? OneNoteNs : root.NamespaceURI;

            int todoIndex = ensureTodoTagDef ? EnsureTagDef(doc, ns, "待办事项", "3") : -1;
            Dictionary<int, int> headingStyles = new Dictionary<int, int>();
            if (headingLevelIfAny >= 1 && headingLevelIfAny <= 6)
                headingStyles[headingLevelIfAny] = EnsureHeadingQuickStyle(doc, ns, headingLevelIfAny);

            // 预扫描 replacement 中是否包含多级标题占位符 {{HEADING_STYLE_1..6}}
            for (int lvl = 1; lvl <= 6; lvl++)
            {
                string token = "{{HEADING_STYLE_" + lvl + "}}";
                for (int i = 0; i < replacementOeXmls.Count; i++)
                {
                    if (replacementOeXmls[i] != null && replacementOeXmls[i].IndexOf(token, StringComparison.Ordinal) >= 0)
                    {
                        if (!headingStyles.ContainsKey(lvl))
                            headingStyles[lvl] = EnsureHeadingQuickStyle(doc, ns, lvl);
                        break;
                    }
                }
            }

            HashSet<string> targetSet = new HashSet<string>(targetObjectIds ?? new List<string>(), StringComparer.Ordinal);
            XmlElement firstTarget = null;
            List<XmlElement> toRemove = new List<XmlElement>();

            XmlNodeList all = doc.GetElementsByTagName("*");
            for (int i = 0; i < all.Count; i++)
            {
                XmlElement el = all[i] as XmlElement;
                if (el == null) continue;
                if (el.LocalName == "OE")
                {
                    string oid = el.GetAttribute("objectID");
                    if (!string.IsNullOrEmpty(oid) && targetSet.Contains(oid))
                    {
                        if (firstTarget == null) firstTarget = el;
                        else toRemove.Add(el);
                    }
                }
                // 清除旧的 selected 属性，避免与新光标锚点冲突（对标 OneMore SelectionRange.Deselect）
                if (el.HasAttribute("selected"))
                    el.RemoveAttribute("selected");
            }

            List<XmlNode> importedNodes = new List<XmlNode>();
            for (int i = 0; i < replacementOeXmls.Count; i++)
            {
                string raw = replacementOeXmls[i] ?? "";
                raw = raw.Replace("{{TODO_INDEX}}", todoIndex >= 0 ? todoIndex.ToString() : "0");
                int defaultStyle = (headingLevelIfAny >= 1 && headingStyles.ContainsKey(headingLevelIfAny))
                    ? headingStyles[headingLevelIfAny] : 0;
                raw = raw.Replace("{{HEADING_STYLE}}", defaultStyle.ToString());
                foreach (KeyValuePair<int, int> kv in headingStyles)
                    raw = raw.Replace("{{HEADING_STYLE_" + kv.Key + "}}", kv.Value.ToString());

                XmlNode imported = ParseFragment(doc, ns, raw);
                if (imported != null) importedNodes.Add(imported);
            }

            XmlElement modifiedOutline = null;
            bool hasTableInReplacement = false;
            for (int i = 0; i < replacementOeXmls.Count; i++)
            {
                if (replacementOeXmls[i] != null && replacementOeXmls[i].IndexOf("<one:Table", StringComparison.Ordinal) >= 0)
                {
                    hasTableInReplacement = true;
                    break;
                }
            }

            if (firstTarget != null && firstTarget.ParentNode != null)
            {
                // 若光标在已有表格单元格内，且待插入内容本身含表格（如插表格/代码框/提示框），
                // 则提升到外层表格所在 OE 之后插入，避免嵌套表格引发 OneNote 布局崩溃。
                if (hasTableInReplacement && HasAncestor(firstTarget, "Table"))
                {
                    XmlElement outerTableOe = FindTopmostTableOe(firstTarget);
                    if (outerTableOe != null && outerTableOe.ParentNode != null)
                    {
                        XmlNode outerParent = outerTableOe.ParentNode;
                        XmlNode afterNode = outerTableOe.NextSibling;
                        for (int i = 0; i < importedNodes.Count; i++)
                            outerParent.InsertBefore(importedNodes[i], afterNode);
                        if (appendTrailingBlankLine)
                            outerParent.InsertBefore(CreateSelectedBlankOe(doc, ns), afterNode);
                        modifiedOutline = FindAncestorElement(outerTableOe, "Outline");
                    }
                }

                if (modifiedOutline == null)
                {
                    XmlNode parent = firstTarget.ParentNode;
                    modifiedOutline = FindAncestorElement(firstTarget, "Outline");

                    // ★ 关键防崩：绝不删除带有实时光标的 firstTarget(objectID)！
                    // 改为原地保留 firstTarget 的 objectID 并替换其子节点与样式，其余新块紧跟其后插入（对标 OneMore）。
                    XmlNode anchor = firstTarget;
                    int startIdx = 0;
                    if (importedNodes.Count > 0 && importedNodes[0] is XmlElement && ((XmlElement)importedNodes[0]).LocalName == "OE")
                    {
                        MutateOeInPlace(firstTarget, (XmlElement)importedNodes[0]);
                        startIdx = 1;
                    }
                    for (int i = startIdx; i < importedNodes.Count; i++)
                    {
                        parent.InsertAfter(importedNodes[i], anchor);
                        anchor = importedNodes[i];
                    }

                    if (appendTrailingBlankLine)
                        parent.InsertAfter(CreateSelectedBlankOe(doc, ns), anchor);

                    for (int i = 0; i < toRemove.Count; i++)
                    {
                        XmlNode rmParent = toRemove[i].ParentNode;
                        if (rmParent != null)
                        {
                            rmParent.RemoveChild(toRemove[i]);
                            EnsureNonEmptyOeChildren(doc, ns, rmParent as XmlElement);
                        }
                    }
                    EnsureNonEmptyOeChildren(doc, ns, parent as XmlElement);
                }
            }
            else
            {
                // 页面暂无活动光标时，自动定位或新建正文 Outline -> OEChildren 并追加到末尾
                XmlElement container = EnsureBodyOeChildren(doc, ns);
                modifiedOutline = FindAncestorElement(container, "Outline");
                for (int i = 0; i < importedNodes.Count; i++)
                    container.AppendChild(importedNodes[i]);
                if (appendTrailingBlankLine)
                    container.AppendChild(CreateSelectedBlankOe(doc, ns));
            }

            PruneUnmodifiedPageChildren(doc, modifiedOutline);
            return doc.OuterXml;
        }

        /// <summary>
        /// 在光标所在段落之后安全追加新块（表格/代码框/提示框/粘贴内容），绝不删除光标所在 OE 的 objectID，
        /// 彻底避免 OneNote 2024 在活动页面写回时因删除实时光标节点触发 mso20win32client 崩溃。
        /// </summary>
        public static string InsertElementsAfterAnchor(string pageXml, List<string> targetObjectIds,
            List<string> newOeXmls, bool appendTrailingBlankLine, bool ensureTodoTagDef)
        {
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            doc.LoadXml(pageXml);
            XmlElement root = doc.DocumentElement;
            if (root == null) return pageXml;
            string ns = string.IsNullOrEmpty(root.NamespaceURI) ? OneNoteNs : root.NamespaceURI;

            int todoIndex = ensureTodoTagDef ? EnsureTagDef(doc, ns, "待办事项", "3") : -1;
            Dictionary<int, int> headingStyles = new Dictionary<int, int>();
            for (int lvl = 1; lvl <= 6; lvl++)
            {
                string token = "{{HEADING_STYLE_" + lvl + "}}";
                for (int i = 0; i < newOeXmls.Count; i++)
                {
                    if (newOeXmls[i] != null && newOeXmls[i].IndexOf(token, StringComparison.Ordinal) >= 0)
                    {
                        if (!headingStyles.ContainsKey(lvl))
                            headingStyles[lvl] = EnsureHeadingQuickStyle(doc, ns, lvl);
                        break;
                    }
                }
            }

            HashSet<string> targetSet = new HashSet<string>(targetObjectIds ?? new List<string>(), StringComparer.Ordinal);
            XmlElement anchorTarget = null;
            XmlNodeList all = doc.GetElementsByTagName("*");
            for (int i = 0; i < all.Count; i++)
            {
                XmlElement el = all[i] as XmlElement;
                if (el == null) continue;
                if (el.LocalName == "OE" && anchorTarget == null)
                {
                    string oid = el.GetAttribute("objectID");
                    if (!string.IsNullOrEmpty(oid) && targetSet.Contains(oid))
                        anchorTarget = el;
                }
                if (el.HasAttribute("selected"))
                    el.RemoveAttribute("selected");
            }

            List<XmlNode> importedNodes = new List<XmlNode>();
            bool hasTableInInsertion = false;
            for (int i = 0; i < newOeXmls.Count; i++)
            {
                string raw = newOeXmls[i] ?? "";
                if (raw.IndexOf("<one:Table", StringComparison.Ordinal) >= 0) hasTableInInsertion = true;
                raw = raw.Replace("{{TODO_INDEX}}", todoIndex >= 0 ? todoIndex.ToString() : "0");
                raw = raw.Replace("{{HEADING_STYLE}}", "0");
                foreach (KeyValuePair<int, int> kv in headingStyles)
                    raw = raw.Replace("{{HEADING_STYLE_" + kv.Key + "}}", kv.Value.ToString());
                XmlNode imported = ParseFragment(doc, ns, raw);
                if (imported != null) importedNodes.Add(imported);
            }

            XmlElement modifiedOutline = null;
            if (anchorTarget != null && anchorTarget.ParentNode != null)
            {
                if (hasTableInInsertion && HasAncestor(anchorTarget, "Table"))
                {
                    XmlElement outerTableOe = FindTopmostTableOe(anchorTarget);
                    if (outerTableOe != null && outerTableOe.ParentNode != null)
                        anchorTarget = outerTableOe;
                }
                XmlNode parent = anchorTarget.ParentNode;
                modifiedOutline = FindAncestorElement(anchorTarget, "Outline");
                XmlNode cursor = anchorTarget;
                for (int i = 0; i < importedNodes.Count; i++)
                {
                    parent.InsertAfter(importedNodes[i], cursor);
                    cursor = importedNodes[i];
                }
                if (appendTrailingBlankLine)
                    parent.InsertAfter(CreateBlankOe(doc, ns, false), cursor);
            }
            else
            {
                XmlElement container = EnsureBodyOeChildren(doc, ns);
                modifiedOutline = FindAncestorElement(container, "Outline");
                for (int i = 0; i < importedNodes.Count; i++)
                    container.AppendChild(importedNodes[i]);
                if (appendTrailingBlankLine)
                    container.AppendChild(CreateBlankOe(doc, ns, false));
            }

            PruneUnmodifiedPageChildren(doc, modifiedOutline);
            return doc.OuterXml;
        }

        private static void MutateOeInPlace(XmlElement targetOe, XmlElement sourceOe)
        {
            if (targetOe == null || sourceOe == null) return;
            while (targetOe.FirstChild != null)
                targetOe.RemoveChild(targetOe.FirstChild);

            string[] copyAttrs = new string[] { "quickStyleIndex", "spaceBefore", "spaceAfter", "alignment" };
            for (int i = 0; i < copyAttrs.Length; i++)
            {
                string attr = copyAttrs[i];
                if (sourceOe.HasAttribute(attr))
                    targetOe.SetAttribute(attr, sourceOe.GetAttribute(attr));
                else if (attr != "alignment" && targetOe.HasAttribute(attr))
                    targetOe.RemoveAttribute(attr);
            }

            List<XmlNode> children = new List<XmlNode>();
            for (XmlNode n = sourceOe.FirstChild; n != null; n = n.NextSibling)
                children.Add(n);
            for (int i = 0; i < children.Count; i++)
                targetOe.AppendChild(children[i]);
        }

        /// <summary>在页面正文顶部插入页内目录块。</summary>
        public static string PrependElementToPageTop(string pageXml, string oeXml)
        {
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            doc.LoadXml(pageXml);
            XmlElement root = doc.DocumentElement;
            if (root == null) return pageXml;
            string ns = string.IsNullOrEmpty(root.NamespaceURI) ? OneNoteNs : root.NamespaceURI;

            XmlNodeList all = doc.GetElementsByTagName("*");
            for (int i = 0; i < all.Count; i++)
            {
                XmlElement el = all[i] as XmlElement;
                if (el != null && el.HasAttribute("selected")) el.RemoveAttribute("selected");
            }

            XmlElement container = EnsureBodyOeChildren(doc, ns);
            XmlElement modifiedOutline = FindAncestorElement(container, "Outline");
            XmlNode imported = ParseFragment(doc, ns, oeXml);
            if (imported != null)
            {
                if (container.FirstChild != null)
                {
                    container.InsertBefore(CreateBlankOe(doc, ns, false), container.FirstChild);
                    container.InsertBefore(imported, container.FirstChild);
                }
                else
                {
                    container.AppendChild(imported);
                    container.AppendChild(CreateBlankOe(doc, ns, true));
                }
            }
            PruneUnmodifiedPageChildren(doc, modifiedOutline);
            return doc.OuterXml;
        }

        /// <summary>
        /// 仅保留 TagDef、QuickStyleDef 与实际被修改的那个 Outline，裁剪未改动的 Title/Image/Ink/其他 Outline，
        /// 遵循 OneNote UpdatePageContent 局部合并最佳实践，避免大页面或含图片/墨迹页面写回时触发 mso20win32client 崩溃。
        /// </summary>
        private static void PruneUnmodifiedPageChildren(XmlDocument doc, XmlElement keepOutline)
        {
            if (doc == null || doc.DocumentElement == null || keepOutline == null) return;
            XmlElement root = doc.DocumentElement;
            List<XmlNode> drop = new List<XmlNode>();
            for (XmlNode n = root.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement el = n as XmlElement;
                if (el == null) continue;
                if (el == keepOutline) continue;
                if (el.LocalName == "TagDef" || el.LocalName == "QuickStyleDef") continue;
                drop.Add(el);
            }
            for (int i = 0; i < drop.Count; i++)
                root.RemoveChild(drop[i]);
        }

        private static void EnsureNonEmptyOeChildren(XmlDocument doc, string ns, XmlElement oeChildren)
        {
            if (oeChildren == null || oeChildren.LocalName != "OEChildren") return;
            for (XmlNode n = oeChildren.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement el = n as XmlElement;
                if (el != null && el.LocalName == "OE") return;
            }
            oeChildren.AppendChild(CreateBlankOe(doc, ns, false));
        }

        private static XmlElement FindAncestorElement(XmlNode node, string localName)
        {
            for (XmlNode p = node; p != null; p = p.ParentNode)
            {
                XmlElement el = p as XmlElement;
                if (el != null && el.LocalName == localName) return el;
            }
            return null;
        }

        private static XmlElement FindTopmostTableOe(XmlElement node)
        {
            XmlElement topmost = null;
            for (XmlNode p = node; p != null; p = p.ParentNode)
            {
                XmlElement el = p as XmlElement;
                if (el != null && el.LocalName == "Table")
                {
                    XmlElement oe = el.ParentNode as XmlElement;
                    if (oe != null && oe.LocalName == "OE") topmost = oe;
                }
            }
            return topmost;
        }

        private static XmlElement CreateSelectedBlankOe(XmlDocument doc, string ns)
        {
            return CreateBlankOe(doc, ns, true);
        }

        private static XmlElement CreateBlankOe(XmlDocument doc, string ns, bool selected)
        {
            XmlElement blank = doc.CreateElement("one", "OE", ns);
            XmlElement t = doc.CreateElement("one", "T", ns);
            if (selected) t.SetAttribute("selected", "all");
            t.AppendChild(doc.CreateCDataSection(""));
            blank.AppendChild(t);
            return blank;
        }

        private static XmlElement EnsureBodyOeChildren(XmlDocument doc, string ns)
        {
            XmlElement root = doc.DocumentElement;
            XmlElement lastOutline = null;
            for (XmlNode n = root.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement el = n as XmlElement;
                if (el != null && el.LocalName == "Outline") lastOutline = el;
            }
            if (lastOutline == null)
            {
                lastOutline = doc.CreateElement("one", "Outline", ns);
                root.AppendChild(lastOutline);
            }
            for (XmlNode n = lastOutline.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement el = n as XmlElement;
                if (el != null && el.LocalName == "OEChildren") return el;
            }
            XmlElement children = doc.CreateElement("one", "OEChildren", ns);
            lastOutline.AppendChild(children);
            return children;
        }

        // ---- 原生元素 XML 构造器 ----

        public static string BuildHeadingOe(int level, string inlineHtml)
        {
            int clamped = level < 1 ? 1 : (level > 6 ? 6 : level);
            int pt = clamped == 1 ? 16 : (clamped == 2 ? 14 : (clamped == 3 ? 12 : 11));
            string color = clamped <= 2 ? "#1E4E79" : "#4A0F6B";
            return "<one:OE quickStyleIndex=\"{{HEADING_STYLE_" + clamped + "}}\" spaceBefore=\"8.0\" spaceAfter=\"4.0\"><one:T><![CDATA[<span style=\"font-size:" + pt +
                "pt;font-weight:bold;color:" + color + "\">" + inlineHtml + "</span>]]></one:T></one:OE>";
        }

        public static string BuildBulletOe(string inlineHtml)
        {
            return "<one:OE><one:List><one:Bullet bullet=\"2\" fontSize=\"11.0\" /></one:List><one:T><![CDATA[" +
                EscapeCdata(inlineHtml) + "]]></one:T></one:OE>";
        }

        public static string BuildTodoOe(string inlineHtml, bool completed)
        {
            string completedAttr = completed ? "true" : "false";
            string dateAttrs = "";
            if (completed)
            {
                string utcNow = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.000Z", CultureInfo.InvariantCulture);
                dateAttrs = " creationDate=\"" + utcNow + "\" completionDate=\"" + utcNow + "\"";
            }
            return "<one:OE><one:Tag index=\"{{TODO_INDEX}}\" completed=\"" + completedAttr +
                "\" disabled=\"false\"" + dateAttrs + " /><one:T><![CDATA[" + EscapeCdata(inlineHtml) + "]]></one:T></one:OE>";
        }

        public static string BuildDividerOe()
        {
            return "<one:OE><one:T><![CDATA[<span style=\"color:#D0D0DA\">──────────────────────────────────────────────</span>]]></one:T></one:OE>";
        }

        public static string BuildCalloutOe(CalloutKind kind, string inlineHtml)
        {
            return BuildCalloutOe(kind, new List<string> { inlineHtml ?? "" });
        }

        public static string BuildCalloutOe(CalloutKind kind, IList<string> lineHtmls)
        {
            string bg = "#F5F5F8";
            string barColor = "#7719AA";
            string titleColor = "#4C1D95";
            string title = "";
            if (kind == CalloutKind.Info) { bg = "#EEF6FC"; barColor = "#0284C7"; titleColor = "#0369A1"; title = "信息"; }
            else if (kind == CalloutKind.Warning) { bg = "#FDF6E7"; barColor = "#D97706"; titleColor = "#B45309"; title = "警告"; }
            else if (kind == CalloutKind.Danger) { bg = "#FDEBEC"; barColor = "#DC2626"; titleColor = "#B91C1C"; title = "危险"; }
            else if (kind == CalloutKind.Success) { bg = "#EDF6F0"; barColor = "#0F7B6C"; titleColor = "#0F7B6C"; title = "提示"; }

            string barSpan = "<span style=\"color:" + barColor + "\">\u258E</span> ";
            StringBuilder inner = new StringBuilder();
            if (!string.IsNullOrEmpty(title))
            {
                string titleHtml = barSpan + "<span style=\"font-weight:bold;color:" + titleColor + ";font-size:10.5pt\">" + title + "</span>";
                inner.Append("<one:OE spaceAfter=\"2.0\"><one:T><![CDATA[").Append(EscapeCdata(titleHtml)).Append("]]></one:T></one:OE>");
            }

            if (lineHtmls == null || lineHtmls.Count == 0)
            {
                if (string.IsNullOrEmpty(title))
                    inner.Append("<one:OE><one:T><![CDATA[").Append(EscapeCdata(barSpan + "&nbsp;")).Append("]]></one:T></one:OE>");
            }
            else
            {
                for (int i = 0; i < lineHtmls.Count; i++)
                {
                    string lineHtml = lineHtmls[i] ?? "";
                    string rowHtml = barSpan + (string.IsNullOrEmpty(lineHtml) ? "&nbsp;" : lineHtml);
                    inner.Append("<one:OE><one:T><![CDATA[").Append(EscapeCdata(rowHtml)).Append("]]></one:T></one:OE>");
                }
            }

            return "<one:OE spaceBefore=\"6.0\" spaceAfter=\"6.0\"><one:Table bordersVisible=\"false\"><one:Columns>" +
                   "<one:Column index=\"0\" width=\"540.0\" isLocked=\"false\" />" +
                   "</one:Columns><one:Row>" +
                   "<one:Cell shadingColor=\"" + bg + "\"><one:OEChildren>" + inner.ToString() + "</one:OEChildren></one:Cell>" +
                   "</one:Row></one:Table></one:OE>";
        }

        public static string BuildDetailsBoxOe(string summaryHtml, IList<string> bodyLineHtmls)
        {
            return BuildDetailsBoxOe(summaryHtml, bodyLineHtmls, false);
        }

        public static string BuildDetailsBoxOe(string summaryHtml, IList<string> bodyLineHtmls, bool isOpen)
        {
            string head = "<span style=\"font-weight:bold;color:#334155\">\u25B8 " +
                (string.IsNullOrEmpty(summaryHtml) ? "详细内容" : summaryHtml) + "</span>";

            StringBuilder children = new StringBuilder();
            if (bodyLineHtmls != null)
            {
                for (int i = 0; i < bodyLineHtmls.Count; i++)
                {
                    string ln = bodyLineHtmls[i];
                    if (string.IsNullOrEmpty(ln)) continue;
                    children.Append("<one:OE><one:T><![CDATA[").Append(EscapeCdata(ln)).Append("]]></one:T></one:OE>");
                }
            }

            if (children.Length == 0)
            {
                return "<one:OE spaceBefore=\"4.0\" spaceAfter=\"4.0\"><one:T><![CDATA[" + EscapeCdata(head) + "]]></one:T></one:OE>";
            }

            string collapsedAttr = isOpen ? "" : " collapsed=\"true\"";
            return "<one:OE spaceBefore=\"4.0\" spaceAfter=\"4.0\"" + collapsedAttr + "><one:T><![CDATA[" +
                   EscapeCdata(head) + "]]></one:T><one:OEChildren>" + children.ToString() + "</one:OEChildren></one:OE>";
        }

        public static string NormalizeRemoteImageUrl(string url)
        {
            string trimmed = (url ?? "").Trim();
            if (string.IsNullOrEmpty(trimmed)) return "";
            Uri uri;
            if (!Uri.TryCreate(trimmed, UriKind.Absolute, out uri)) return trimmed;
            if (string.Equals(uri.Host, "placehold.co", StringComparison.OrdinalIgnoreCase))
            {
                string path = uri.AbsolutePath ?? "";
                string lowerPath = path.ToLowerInvariant();
                if (!lowerPath.EndsWith(".png") && !lowerPath.EndsWith(".jpg") &&
                    !lowerPath.EndsWith(".jpeg") && !lowerPath.EndsWith(".gif") &&
                    !lowerPath.EndsWith(".bmp") && !lowerPath.EndsWith(".webp"))
                {
                    int qIdx = trimmed.IndexOf('?');
                    if (qIdx >= 0) return trimmed.Substring(0, qIdx) + ".png" + trimmed.Substring(qIdx);
                    int hIdx = trimmed.IndexOf('#');
                    if (hIdx >= 0) return trimmed.Substring(0, hIdx) + ".png" + trimmed.Substring(hIdx);
                    return trimmed + ".png";
                }
            }
            return trimmed;
        }

        private static bool IsPrivateOrLoopbackIp(IPAddress ip)
        {
            if (ip == null) return true;
            if (IPAddress.IsLoopback(ip) || ip.Equals(IPAddress.Any) || ip.Equals(IPAddress.IPv6Any) || ip.Equals(IPAddress.IPv6None))
                return true;

            if (ip.AddressFamily == AddressFamily.InterNetworkV6)
            {
                if (ip.IsIPv6LinkLocal || ip.IsIPv6SiteLocal || ip.IsIPv6Multicast) return true;
                byte[] v6 = ip.GetAddressBytes();
                if (v6.Length == 16)
                {
                    // Unique local addresses (fc00::/7)
                    if ((v6[0] & 0xFE) == 0xFC) return true;
                    // IPv4-mapped IPv6 (::ffff:a.b.c.d)
                    bool isMapped = true;
                    for (int i = 0; i < 10; i++) { if (v6[i] != 0) { isMapped = false; break; } }
                    if (isMapped && v6[10] == 0xFF && v6[11] == 0xFF)
                    {
                        byte[] v4 = new byte[] { v6[12], v6[13], v6[14], v6[15] };
                        return IsPrivateOrLoopbackIp(new IPAddress(v4));
                    }
                }
                return false;
            }

            if (ip.AddressFamily == AddressFamily.InterNetwork)
            {
                byte[] b = ip.GetAddressBytes();
                if (b.Length == 4)
                {
                    if (b[0] == 0 || b[0] == 10 || b[0] == 127) return true;
                    if (b[0] == 169 && b[1] == 254) return true;
                    if (b[0] == 172 && b[1] >= 16 && b[1] <= 31) return true;
                    if (b[0] == 192 && b[1] == 168) return true;
                    if (b[0] == 100 && b[1] >= 64 && b[1] <= 127) return true; // CGNAT
                    if (b[0] >= 224) return true;
                }
                return false;
            }
            return true;
        }

        public static bool IsSafeRemoteImageUrl(string url)
        {
            Uri uri;
            if (string.IsNullOrWhiteSpace(url) || !Uri.TryCreate(url.Trim(), UriKind.Absolute, out uri))
                return false;
            if (!string.Equals(uri.Scheme, Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                return false;

            string host = (uri.DnsSafeHost ?? "").Trim().TrimEnd('.').ToLowerInvariant();
            if (string.IsNullOrEmpty(host)) return false;
            if (host == "localhost" || host.EndsWith(".localhost") || host.EndsWith(".local") || host.EndsWith(".internal"))
                return false;

            IPAddress literalIp;
            if (IPAddress.TryParse(host, out literalIp))
                return !IsPrivateOrLoopbackIp(literalIp);

            return true;
        }

        private static bool IsSafeResolvedHost(string host)
        {
            if (string.IsNullOrWhiteSpace(host)) return false;
            IPAddress literalIp;
            if (IPAddress.TryParse(host, out literalIp))
                return !IsPrivateOrLoopbackIp(literalIp);
            try
            {
                IPAddress[] addrs = Dns.GetHostAddresses(host);
                if (addrs == null || addrs.Length == 0) return false;
                for (int i = 0; i < addrs.Length; i++)
                {
                    if (IsPrivateOrLoopbackIp(addrs[i])) return false;
                }
                return true;
            }
            catch { return false; }
        }

        public static bool IsSafeImageDimensions(int width, int height, int maxWidthPx, out int targetW, out int targetH)
        {
            targetW = width;
            targetH = height;
            if (width <= 0 || height <= 0 || width > 16384 || height > 16384)
                return false;
            if ((long)width * (long)height > 64000000L)
                return false;

            if (width > maxWidthPx)
            {
                double ratio = (double)maxWidthPx / width;
                int scaledH = Math.Max(1, (int)Math.Round(height * ratio));
                if (scaledH > 8192) return false;
                targetW = maxWidthPx;
                targetH = scaledH;
                return true;
            }

            if (height > 8192) return false;
            return true;
        }

        public static string TryBuildImageOeFromSource(string src, string alt)
        {
            const int MaxImageBytes = 8 * 1024 * 1024;
            const int MaxWidthPx = 680;
            const int MaxRedirects = 3;
            try
            {
                string s = (src ?? "").Trim();
                if (string.IsNullOrEmpty(s)) return null;

                byte[] rawBytes = null;
                if (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                    s.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                {
                    string fetchUrl = NormalizeRemoteImageUrl(s);
                    try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { }

                    for (int hop = 0; hop <= MaxRedirects; hop++)
                    {
                        if (!IsSafeRemoteImageUrl(fetchUrl)) return null;
                        Uri curUri;
                        if (!Uri.TryCreate(fetchUrl, UriKind.Absolute, out curUri) || !IsSafeResolvedHost(curUri.DnsSafeHost))
                            return null;

                        HttpWebRequest req = (HttpWebRequest)WebRequest.Create(curUri);
                        req.Method = "GET";
                        req.AllowAutoRedirect = false;
                        req.Timeout = 6000;
                        req.ReadWriteTimeout = 6000;
                        req.UserAgent = "Mozilla/5.0";
                        req.Accept = "image/png,image/jpeg,image/gif,image/bmp,*/*";

                        using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                        {
                            int code = (int)resp.StatusCode;
                            if (code >= 300 && code < 400)
                            {
                                string loc = resp.Headers["Location"];
                                Uri nextUri;
                                if (string.IsNullOrWhiteSpace(loc) || !Uri.TryCreate(curUri, loc.Trim(), out nextUri))
                                    return null;
                                fetchUrl = nextUri.AbsoluteUri;
                                continue;
                            }
                            if (code < 200 || code >= 300) return null;
                            using (Stream st = resp.GetResponseStream())
                            using (MemoryStream ms = new MemoryStream())
                            {
                                if (st == null) return null;
                                byte[] buf = new byte[16384];
                                int total = 0;
                                int read;
                                while ((read = st.Read(buf, 0, buf.Length)) > 0)
                                {
                                    total += read;
                                    if (total > MaxImageBytes) return null;
                                    ms.Write(buf, 0, read);
                                }
                                rawBytes = ms.ToArray();
                            }
                            break;
                        }
                    }
                    if (rawBytes == null) return null;
                }
                else
                {
                    string localPath = s;
                    if (s.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
                    {
                        Uri u;
                        if (Uri.TryCreate(s, UriKind.Absolute, out u)) localPath = u.LocalPath;
                    }
                    if (!File.Exists(localPath)) return null;
                    FileInfo fi = new FileInfo(localPath);
                    if (fi.Length <= 0 || fi.Length > MaxImageBytes) return null;
                    rawBytes = File.ReadAllBytes(localPath);
                }

                if (rawBytes == null || rawBytes.Length < 8) return null;

                using (MemoryStream inMs = new MemoryStream(rawBytes))
                using (Image img = Image.FromStream(inMs))
                using (MemoryStream outMs = new MemoryStream())
                {
                    int targetW, targetH;
                    if (!IsSafeImageDimensions(img.Width, img.Height, MaxWidthPx, out targetW, out targetH))
                        return null;

                    if (img.Width > MaxWidthPx)
                    {
                        using (Bitmap scaled = new Bitmap(targetW, targetH, PixelFormat.Format32bppArgb))
                        using (Graphics g = Graphics.FromImage(scaled))
                        {
                            g.SmoothingMode = SmoothingMode.HighQuality;
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            g.DrawImage(img, 0, 0, targetW, targetH);
                            scaled.Save(outMs, ImageFormat.Png);
                        }
                    }
                    else
                    {
                        img.Save(outMs, ImageFormat.Png);
                    }

                    byte[] pngBytes = outMs.ToArray();
                    if (pngBytes.Length == 0) return null;
                    return "<one:OE spaceBefore=\"4.0\" spaceAfter=\"4.0\"><one:Image format=\"png\"><one:Data>" +
                           Convert.ToBase64String(pngBytes) +
                           "</one:Data></one:Image></one:OE>";
                }
            }
            catch
            {
                return null;
            }
        }

        public static string BuildFootnoteOe(string id, string inlineHtml)
        {
            string badge = "<span style=\"font-family:Consolas,monospace;font-size:8.5pt;color:#6D28D9;font-weight:bold\">[" +
                WebUtility.HtmlEncode(id ?? "") + "]</span> ";
            string body = "<span style=\"font-size:9pt;color:#64748B\">" + (inlineHtml ?? "") + "</span>";
            return "<one:OE><one:T><![CDATA[" + EscapeCdata(badge + body) + "]]></one:T></one:OE>";
        }

        public static string BuildTocCardFromMarkdown(string markdown)
        {
            if (string.IsNullOrEmpty(markdown)) return "";
            string[] lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            bool inCode = false;
            List<string> itemOes = new List<string>();
            itemOes.Add("<one:OE spaceAfter=\"4.0\"><one:T><![CDATA[<span style=\"font-weight:bold;color:#5B21B6;font-size:10.5pt\">📑 页面目录</span>]]></one:T></one:OE>");
            int count = 0;
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                if (Regex.IsMatch(line, @"^\s*(```+|~~~+)"))
                {
                    inCode = !inCode;
                    continue;
                }
                if (inCode) continue;
                Match m = Regex.Match(line, @"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$");
                if (!m.Success) continue;
                int lvl = m.Groups[1].Length;
                string rawTitle = m.Groups[2].Value.Trim();
                if (string.IsNullOrEmpty(rawTitle)) continue;
                count++;
                string indent = lvl > 1 ? new string('\u00A0', (lvl - 1) * 3) : "";
                string bullet = lvl == 1 ? "• " : (lvl == 2 ? "◦ " : "▪ ");
                string color = lvl == 1 ? "#1E293B" : "#475569";
                string rowHtml = "<span style=\"font-size:9.5pt;color:" + color + "\">" + indent + bullet +
                    WebUtility.HtmlEncode(rawTitle) + "</span>";
                itemOes.Add("<one:OE><one:T><![CDATA[" + EscapeCdata(rowHtml) + "]]></one:T></one:OE>");
            }
            if (count == 0)
            {
                itemOes.Add("<one:OE><one:T><![CDATA[<span style=\"font-size:9.5pt;color:#64748B\">（当前文稿暂无标题）</span>]]></one:T></one:OE>");
            }
            return "<one:OE spaceBefore=\"4.0\" spaceAfter=\"8.0\"><one:Table bordersVisible=\"true\"><one:Columns><one:Column index=\"0\" width=\"540.0\" isLocked=\"true\" /></one:Columns>" +
                   "<one:Row><one:Cell shadingColor=\"#F9FAFB\"><one:OEChildren>" +
                   string.Join("", itemOes.ToArray()) +
                   "</one:OEChildren></one:Cell></one:Row></one:Table></one:OE>";
        }

        public static string BuildCodeBoxOe(string code, string language)
        {
            string langLabel = string.IsNullOrWhiteSpace(language) ? "code" : language.Trim().ToLowerInvariant();
            string headerHtml = "<span style=\"font-family:'Segoe UI',sans-serif;font-size:8.5pt;color:#64748B;font-weight:bold\">" +
                WebUtility.HtmlEncode(langLabel.ToUpperInvariant()) + "</span>";

            string[] rawLines = (code ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            StringBuilder lineOes = new StringBuilder();
            for (int i = 0; i < rawLines.Length; i++)
            {
                string hl = CodeSyntaxHighlighter.HighlightToHtml(rawLines[i], langLabel);
                string codeHtml = "<span style=\"font-family:Consolas,monospace;font-size:10pt;color:#1E293B\">" +
                    (string.IsNullOrEmpty(hl) ? "&nbsp;" : hl) + "</span>";
                lineOes.Append("<one:OE><one:T><![CDATA[").Append(EscapeCdata(codeHtml)).Append("]]></one:T></one:OE>");
            }

            return "<one:OE><one:Table bordersVisible=\"true\"><one:Columns><one:Column index=\"0\" width=\"560.0\" isLocked=\"true\" /></one:Columns>" +
                   "<one:Row><one:Cell shadingColor=\"#F8FAFC\"><one:OEChildren>" +
                   "<one:OE><one:T><![CDATA[" + EscapeCdata(headerHtml) + "]]></one:T></one:OE>" +
                   lineOes.ToString() +
                   "</one:OEChildren></one:Cell></one:Row></one:Table></one:OE>";
        }

        public static string BuildTableOe(List<List<string>> rows)
        {
            return BuildTableOe(rows, null);
        }

        public static string BuildTableOe(List<List<string>> rows, List<string> alignments)
        {
            if (rows == null || rows.Count == 0) return "";
            int cols = 0;
            for (int r = 0; r < rows.Count; r++) if (rows[r].Count > cols) cols = rows[r].Count;
            if (cols == 0) return "";

            StringBuilder sb = new StringBuilder();
            sb.Append("<one:OE><one:Table bordersVisible=\"true\"><one:Columns>");
            int colW = Math.Max(90, Math.Min(185, 540 / cols));
            for (int c = 0; c < cols; c++)
                sb.Append("<one:Column index=\"").Append(c).Append("\" width=\"").Append(colW).Append(".0\" isLocked=\"true\" />");
            sb.Append("</one:Columns>");
            for (int r = 0; r < rows.Count; r++)
            {
                sb.Append("<one:Row>");
                for (int c = 0; c < cols; c++)
                {
                    string cell = c < rows[r].Count ? rows[r][c] : "";
                    string html = r == 0
                        ? ("<span style=\"font-weight:bold;color:#4C1D95\">" + FormatInlineRichHtml(cell) + "</span>")
                        : FormatInlineRichHtml(cell);
                    string shading = r == 0 ? " shadingColor=\"#F3E8FF\"" : "";
                    string alignAttr = "";
                    if (alignments != null && c < alignments.Count)
                    {
                        string al = alignments[c];
                        if (al == "center" || al == "right")
                            alignAttr = " alignment=\"" + al + "\"";
                    }
                    sb.Append("<one:Cell").Append(shading).Append("><one:OEChildren><one:OE").Append(alignAttr).Append("><one:T><![CDATA[")
                      .Append(EscapeCdata(html)).Append("]]></one:T></one:OE></one:OEChildren></one:Cell>");
                }
                sb.Append("</one:Row>");
            }
            sb.Append("</one:Table></one:OE>");
            return sb.ToString();
        }

        public static string BuildParagraphOe(string inlineHtml)
        {
            return "<one:OE><one:T><![CDATA[" + EscapeCdata(inlineHtml) + "]]></one:T></one:OE>";
        }

        /// <summary>扫描页面中的所有标题段落并构造可跳转的 Notion 风格页内目录卡片。</summary>
        public static string BuildTocCardFromPageXml(string pageXml, Func<string, string> resolveObjectHyperlink, out int headingCount)
        {
            headingCount = 0;
            if (string.IsNullOrEmpty(pageXml)) return null;
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            doc.LoadXml(pageXml);

            Dictionary<string, int> styleLevels = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            XmlNodeList qdefs = doc.GetElementsByTagName("*");
            for (int i = 0; i < qdefs.Count; i++)
            {
                XmlElement q = qdefs[i] as XmlElement;
                if (q == null || q.LocalName != "QuickStyleDef") continue;
                string idx = q.GetAttribute("index");
                string name = (q.GetAttribute("name") ?? "").Trim().ToLowerInvariant();
                Match m = Regex.Match(name, @"^h([1-6])$");
                if (m.Success && !string.IsNullOrEmpty(idx))
                    styleLevels[idx] = int.Parse(m.Groups[1].Value);
            }

            List<string> itemOes = new List<string>();
            itemOes.Add("<one:OE spaceAfter=\"4.0\"><one:T><![CDATA[<span style=\"font-weight:bold;color:#5B21B6;font-size:10.5pt\">📑 页面目录</span>]]></one:T></one:OE>");

            for (int i = 0; i < qdefs.Count; i++)
            {
                XmlElement el = qdefs[i] as XmlElement;
                if (el == null || el.LocalName != "OE") continue;
                if (HasAncestor(el, "Title") || HasAncestor(el, "Table")) continue;

                int lvl = 0;
                string qIdx = el.GetAttribute("quickStyleIndex");
                if (!string.IsNullOrEmpty(qIdx) && styleLevels.ContainsKey(qIdx))
                    lvl = styleLevels[qIdx];
                else
                {
                    string rawInner = el.InnerText ?? "";
                    if (Regex.IsMatch(rawInner, @"font-weight\s*:\s*bold", RegexOptions.IgnoreCase) &&
                        Regex.IsMatch(rawInner, @"font-size\s*:\s*(1[2-9]|[2-4]\d)", RegexOptions.IgnoreCase))
                    {
                        lvl = rawInner.IndexOf("16pt", StringComparison.OrdinalIgnoreCase) >= 0 ? 1
                            : (rawInner.IndexOf("14pt", StringComparison.OrdinalIgnoreCase) >= 0 ? 2 : 3);
                    }
                }
                if (lvl <= 0) continue;

                string text = ExtractPlainTextFromOe(el).Trim();
                if (string.IsNullOrEmpty(text)) continue;

                headingCount++;
                string oid = el.GetAttribute("objectID");
                string link = resolveObjectHyperlink != null && !string.IsNullOrEmpty(oid) ? resolveObjectHyperlink(oid) : "";
                string indent = lvl > 1 ? new string('\u00A0', (lvl - 1) * 4) : "";
                string bullet = lvl == 1 ? "• " : "◦ ";
                string encoded = WebUtility.HtmlEncode(text);
                string body = !string.IsNullOrEmpty(link)
                    ? (indent + bullet + "<a href=\"" + WebUtility.HtmlEncode(link) + "\">" + encoded + "</a>")
                    : (indent + bullet + "<span style=\"color:#334155\">" + encoded + "</span>");
                itemOes.Add("<one:OE><one:T><![CDATA[" + EscapeCdata(body) + "]]></one:T></one:OE>");
            }

            if (headingCount == 0) return null;
            return "<one:OE spaceBefore=\"4.0\" spaceAfter=\"8.0\"><one:Table bordersVisible=\"true\"><one:Columns><one:Column index=\"0\" width=\"520\" isLocked=\"false\" /></one:Columns>" +
                   "<one:Row><one:Cell shadingColor=\"#FAF5FF\"><one:OEChildren>" +
                   string.Join("", itemOes.ToArray()) +
                   "</one:OEChildren></one:Cell></one:Row></one:Table></one:OE>";
        }

        /// <summary>智能合并多行碎片文本（中文字间无缝拼接，西文单词间保留空格，空行保留分段）。</summary>
        public static List<string> MergeBrokenParagraphsToOes(string rawText)
        {
            List<string> paragraphs = new List<string>();
            if (string.IsNullOrWhiteSpace(rawText)) return paragraphs;

            string[] lines = rawText.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            StringBuilder cur = new StringBuilder();
            for (int i = 0; i < lines.Length; i++)
            {
                string trimmed = lines[i].Trim();
                if (trimmed.Length == 0)
                {
                    if (cur.Length > 0)
                    {
                        paragraphs.Add(BuildParagraphOe(FormatInlineRichHtml(cur.ToString())));
                        cur.Length = 0;
                    }
                    continue;
                }
                if (cur.Length == 0)
                {
                    cur.Append(trimmed);
                }
                else
                {
                    char prev = cur[cur.Length - 1];
                    char next = trimmed[0];
                    bool needSpace = IsAsciiWordChar(prev) && IsAsciiWordChar(next);
                    if (needSpace) cur.Append(' ');
                    cur.Append(trimmed);
                }
            }
            if (cur.Length > 0)
                paragraphs.Add(BuildParagraphOe(FormatInlineRichHtml(cur.ToString())));
            return paragraphs;
        }

        private static bool IsAsciiWordChar(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9');
        }

        /// <summary>把行内 Markdown（粗体/斜体/粗斜体/删除线/高亮==/下划线++/HTML内联标签/行内公式/上标/下标/按键/脚注/代码/图片/链接/裸URL/反斜杠转义）转为 OneNote 兼容内联 HTML。</summary>
        public static string FormatInlineRichHtml(string text)
        {
            string src = text ?? "";
            List<string> codeHolders = new List<string>();
            List<string> escHolders = new List<string>();
            List<string> mathHolders = new List<string>();
            List<string> linkHolders = new List<string>();

            // 1. 优先保护行内代码 `code`
            src = Regex.Replace(src, @"`([^`\n]+)`", delegate(Match m)
            {
                int idx = codeHolders.Count;
                codeHolders.Add("<span style=\"font-family:Consolas,monospace;font-size:10pt;background:#F1F1F5;color:#B52A5B\">&nbsp;" +
                    WebUtility.HtmlEncode(m.Groups[1].Value) + "&nbsp;</span>");
                return "\uE010" + idx + "\uE011";
            });

            // 2. 保护反斜杠转义（\* \# \[ \] 等），还原为字面字符，不被后续语法误解析
            src = Regex.Replace(src, @"\\([\\*#\[\]()_`~=\-+>!|{}])", delegate(Match m)
            {
                int idx = escHolders.Count;
                escHolders.Add(WebUtility.HtmlEncode(m.Groups[1].Value));
                return "\uE020" + idx + "\uE021";
            });

            string s = WebUtility.HtmlEncode(src);

            // 3. 还原受支持的有限安全 HTML 内联标签：<u> / <sub> / <sup> / <kbd>
            s = Regex.Replace(s, @"(?i)&lt;u&gt;([\s\S]+?)&lt;/u&gt;", "<span style=\"text-decoration:underline\">$1</span>");
            s = Regex.Replace(s, @"(?i)&lt;sub&gt;([\s\S]+?)&lt;/sub&gt;", "<sub>$1</sub>");
            s = Regex.Replace(s, @"(?i)&lt;sup&gt;([\s\S]+?)&lt;/sup&gt;", "<sup>$1</sup>");
            s = Regex.Replace(s, @"(?i)&lt;kbd&gt;([^&\n<]+?)&lt;/kbd&gt;",
                "<span style=\"font-family:Consolas,monospace;font-size:9.5pt;background:#EEF2F6;color:#334155;font-weight:bold\">&nbsp;$1&nbsp;</span>");

            // 4. 行内公式 $...$（避免误伤纯货币如 $100）并用占位符保护
            s = Regex.Replace(s, @"(?<!\$)\$(?!\s)([^$\n]+?)(?<!\s)\$(?!\$)", delegate(Match m)
            {
                string rawDecoded = WebUtility.HtmlDecode(m.Groups[1].Value).Trim();
                if (Regex.IsMatch(rawDecoded, @"^\d+(?:[.,]\d+)?$")) return m.Value;
                int idx = mathHolders.Count;
                mathHolders.Add("<span style=\"font-family:'Cambria Math',Georgia,serif;font-size:11pt;color:#1E293B\">" +
                    PrettifyLatexToHtml(rawDecoded) + "</span>");
                return "\uE040" + idx + "\uE041";
            });

            // 5. 图片 ![alt](url) 与 Markdown 链接 [text](url) 放入占位符，避免 URL 内下划线/波浪号被斜体/下标误改
            s = Regex.Replace(s, @"!\[([^\]]*)\]\((https?://[^\s)]+)\)", delegate(Match m)
            {
                string label = string.IsNullOrEmpty(m.Groups[1].Value) ? "查看图片" : m.Groups[1].Value;
                int idx = linkHolders.Count;
                linkHolders.Add("🖼 <a href=\"" + m.Groups[2].Value + "\">" + label + "</a>");
                return "\uE030" + idx + "\uE031";
            });
            s = Regex.Replace(s, @"\[([^\]]+)\]\((https?://[^\s)]+)\)", delegate(Match m)
            {
                int idx = linkHolders.Count;
                linkHolders.Add("<a href=\"" + m.Groups[2].Value + "\">" + m.Groups[1].Value + "</a>");
                return "\uE030" + idx + "\uE031";
            });

            // 6. 裸 URL 自动超链接
            s = Regex.Replace(s, @"(?<![A-Za-z0-9_])(https?://[^\s<>&\uE010-\uE04F""']+)", delegate(Match m)
            {
                string url = m.Groups[1].Value;
                string trail = "";
                while (url.Length > 0)
                {
                    char last = url[url.Length - 1];
                    if (last == '。' || last == '，' || last == '；' || last == '、' ||
                        last == '.' || last == ',' || last == ';' || last == ')' || last == '）')
                    {
                        trail = last + trail;
                        url = url.Substring(0, url.Length - 1);
                    }
                    else break;
                }
                int idx = linkHolders.Count;
                linkHolders.Add("<a href=\"" + url + "\">" + url + "</a>");
                return "\uE030" + idx + "\uE031" + trail;
            });

            // 7. 脚注引用 [^id]
            s = Regex.Replace(s, @"\[\^([^\[\]\n]+)\]",
                "<sup><span style=\"color:#6D28D9;font-weight:bold\">[$1]</span></sup>");

            // 8. 其余行内语法（***粗斜体*** 必须早于 **粗体** 与 *斜体*）
            s = Regex.Replace(s, @"\[\[([^\[\]\n]+)\]\]",
                "<span style=\"font-family:Consolas,monospace;font-size:9.5pt;background:#EEF2F6;color:#334155;font-weight:bold\">&nbsp;$1&nbsp;</span>");
            s = Regex.Replace(s, @"==(.+?)==",
                "<span style=\"background:#FEF08A;color:#1E293B\">$1</span>");
            s = Regex.Replace(s, @"\+\+(.+?)\+\+",
                "<span style=\"text-decoration:underline\">$1</span>");
            s = Regex.Replace(s, @"\*\*\*(.+?)\*\*\*|___(.+?)___", delegate(Match m)
            {
                return "<span style=\"font-weight:bold;font-style:italic\">" + (m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value) + "</span>";
            });
            s = Regex.Replace(s, @"\*\*(.+?)\*\*|__(.+?)__", delegate(Match m)
            {
                return "<span style=\"font-weight:bold\">" + (m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value) + "</span>";
            });
            s = Regex.Replace(s, @"(?<!\*)\*([^*]+)\*(?!\*)|(?<!_)_([^_]+)_(?!_)", delegate(Match m)
            {
                return "<span style=\"font-style:italic\">" + (m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value) + "</span>";
            });
            s = Regex.Replace(s, @"~~(.+?)~~", "<span style=\"text-decoration:line-through\">$1</span>");
            s = Regex.Replace(s, @"\^([^\s\^]+)\^", "<sup>$1</sup>");
            s = Regex.Replace(s, @"(?<!~)~([^\s~]+)~(?!~)", "<sub>$1</sub>");

            // 9. 依次还原占位符
            for (int i = 0; i < linkHolders.Count; i++)
                s = s.Replace("\uE030" + i + "\uE031", linkHolders[i]);
            for (int i = 0; i < mathHolders.Count; i++)
                s = s.Replace("\uE040" + i + "\uE041", mathHolders[i]);
            for (int i = 0; i < escHolders.Count; i++)
                s = s.Replace("\uE020" + i + "\uE021", escHolders[i]);
            for (int i = 0; i < codeHolders.Count; i++)
                s = s.Replace("\uE010" + i + "\uE011", codeHolders[i]);

            return s;
        }

        private static readonly HashSet<string> UprightMathFuncs = new HashSet<string>(StringComparer.Ordinal)
        {
            "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
            "sinh", "cosh", "tanh", "log", "ln", "lg", "exp", "max", "min", "sup",
            "inf", "det", "dim", "ker", "gcd", "mod", "arg", "deg", "lim"
        };

        internal static string PrettifyLatexToHtml(string expr)
        {
            string raw = (expr ?? "").Trim();
            if (string.IsNullOrEmpty(raw)) return "<i>E</i> = <i>mc</i><sup>2</sup>";

            // 常见分数 \frac{a}{b} -> a/b
            raw = Regex.Replace(raw, @"\\frac\{([^{}]+)\}\{([^{}]+)\}", delegate(Match m)
            {
                string num = m.Groups[1].Value.Trim();
                string den = m.Groups[2].Value.Trim();
                return num + "/" + den;
            });

            string[,] syms = new string[,]
            {
                { @"\sum", "∑" }, { @"\prod", "∏" }, { @"\int", "∫" },
                { @"\infty", "∞" }, { @"\sqrt", "√" }, { @"\pm", "±" },
                { @"\times", "×" }, { @"\cdot", "·" }, { @"\leq", "≤" },
                { @"\le", "≤" }, { @"\geq", "≥" }, { @"\ge", "≥" },
                { @"\neq", "≠" }, { @"\ne", "≠" }, { @"\approx", "≈" },
                { @"\rightarrow", "→" }, { @"\to", "→" }, { @"\leftarrow", "←" },
                { @"\alpha", "α" }, { @"\beta", "β" }, { @"\gamma", "γ" },
                { @"\delta", "δ" }, { @"\theta", "θ" }, { @"\lambda", "λ" },
                { @"\mu", "μ" }, { @"\pi", "π" }, { @"\sigma", "σ" }, { @"\omega", "ω" }
            };
            for (int i = 0; i < syms.GetLength(0); i++)
                raw = raw.Replace(syms[i, 0], syms[i, 1]);

            string enc = WebUtility.HtmlEncode(raw);
            enc = Regex.Replace(enc, @"_\{([^{}]+)\}", "<sub>$1</sub>");
            enc = Regex.Replace(enc, @"_([A-Za-z0-9])", "<sub>$1</sub>");
            enc = Regex.Replace(enc, @"\^\{([^{}]+)\}", "<sup>$1</sup>");
            enc = Regex.Replace(enc, @"\^([A-Za-z0-9+\-])", "<sup>$1</sup>");

            // 变量斜体化（跳过 HTML 标签、实体与标准正体函数名）
            enc = Regex.Replace(enc, @"(<[^>]+>|&[A-Za-z0-9#]+;|\\?[A-Za-z]+)", delegate(Match m)
            {
                string tok = m.Value;
                if (tok.StartsWith("<", StringComparison.Ordinal) || tok.StartsWith("&", StringComparison.Ordinal))
                    return tok;
                if (tok.StartsWith("\\", StringComparison.Ordinal))
                {
                    string fn = tok.Substring(1);
                    return UprightMathFuncs.Contains(fn) ? fn : ("<i>" + fn + "</i>");
                }
                if (UprightMathFuncs.Contains(tok)) return tok;
                return "<i>" + tok + "</i>";
            });
            return enc;
        }

        public static string BuildFormulaBoxOe(string formula)
        {
            string expr = string.IsNullOrWhiteSpace(formula) ? "E = mc^2" : formula.Trim();
            string imgOe = LatexMathRenderer.TryBuildFormulaImageOe(expr);
            if (!string.IsNullOrEmpty(imgOe)) return imgOe;

            string headerHtml = "<span style=\"font-family:'Segoe UI',sans-serif;font-size:8.5pt;color:#6D28D9;font-weight:bold\">∑ FORMULA</span>";
            string[] lines = expr.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            StringBuilder lineOes = new StringBuilder();
            for (int i = 0; i < lines.Length; i++)
            {
                string ln = lines[i].Trim();
                if (string.IsNullOrEmpty(ln)) continue;
                string exprHtml = "<span style=\"font-family:'Cambria Math',Consolas,serif;font-size:12pt;color:#1E1B4B\">" +
                    PrettifyLatexToHtml(ln) + "</span>";
                lineOes.Append("<one:OE><one:T><![CDATA[").Append(EscapeCdata(exprHtml)).Append("]]></one:T></one:OE>");
            }
            if (lineOes.Length == 0)
                lineOes.Append("<one:OE><one:T><![CDATA[<span style=\"font-family:'Cambria Math',Consolas,serif;font-size:12pt;color:#1E1B4B\"><i>E</i> = <i>mc</i><sup>2</sup></span>]]></one:T></one:OE>");

            return "<one:OE><one:Table bordersVisible=\"true\"><one:Columns><one:Column index=\"0\" width=\"540.0\" isLocked=\"true\" /></one:Columns>" +
                   "<one:Row><one:Cell shadingColor=\"#F5F3FF\"><one:OEChildren>" +
                   "<one:OE><one:T><![CDATA[" + EscapeCdata(headerHtml) + "]]></one:T></one:OE>" +
                   lineOes.ToString() +
                   "</one:OEChildren></one:Cell></one:Row></one:Table></one:OE>";
        }

        // ---- XML 内部辅助（严格遵循 OneNote 2013 XSD 顺序：TagDef -> QuickStyleDef -> 其余）----

        private static int EnsureTagDef(XmlDocument doc, string ns, string name, string symbol)
        {
            XmlElement root = doc.DocumentElement;
            int maxIdx = -1;
            XmlElement lastTagDef = null;
            for (XmlNode n = root.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement d = n as XmlElement;
                if (d == null || d.LocalName != "TagDef") continue;
                lastTagDef = d;
                int idx;
                if (int.TryParse(d.GetAttribute("index"), out idx) && idx > maxIdx) maxIdx = idx;
                if (d.GetAttribute("symbol") == symbol) return idx;
            }
            int next = maxIdx + 1;
            XmlElement tagDef = doc.CreateElement("one", "TagDef", ns);
            tagDef.SetAttribute("index", next.ToString());
            tagDef.SetAttribute("name", name);
            tagDef.SetAttribute("type", "0");
            tagDef.SetAttribute("symbol", symbol);
            tagDef.SetAttribute("fontColor", "automatic");
            tagDef.SetAttribute("highlightColor", "none");
            if (lastTagDef != null) root.InsertAfter(tagDef, lastTagDef);
            else root.PrependChild(tagDef);
            return next;
        }

        private static int EnsureHeadingQuickStyle(XmlDocument doc, string ns, int level)
        {
            string targetName = "h" + level;
            XmlElement root = doc.DocumentElement;
            int maxIdx = -1;
            XmlElement lastQuick = null;
            XmlElement lastTag = null;
            for (XmlNode n = root.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement d = n as XmlElement;
                if (d == null) continue;
                if (d.LocalName == "TagDef") lastTag = d;
                else if (d.LocalName == "QuickStyleDef")
                {
                    lastQuick = d;
                    int idx;
                    if (int.TryParse(d.GetAttribute("index"), out idx) && idx > maxIdx) maxIdx = idx;
                    if (string.Equals(d.GetAttribute("name"), targetName, StringComparison.OrdinalIgnoreCase))
                        return idx;
                }
            }
            int next = maxIdx + 1;
            int pt = level == 1 ? 16 : (level == 2 ? 14 : (level == 3 ? 12 : 11));
            XmlElement qd = doc.CreateElement("one", "QuickStyleDef", ns);
            qd.SetAttribute("index", next.ToString());
            qd.SetAttribute("name", targetName);
            qd.SetAttribute("fontColor", level <= 2 ? "#1E4E79" : "#4A0F6B");
            qd.SetAttribute("highlightColor", "automatic");
            qd.SetAttribute("font", "Microsoft YaHei");
            qd.SetAttribute("fontSize", pt.ToString() + ".0");
            qd.SetAttribute("bold", "true");
            qd.SetAttribute("italic", "false");
            qd.SetAttribute("underline", "false");
            qd.SetAttribute("strikethrough", "false");
            qd.SetAttribute("superscript", "false");
            qd.SetAttribute("subscript", "false");
            qd.SetAttribute("spaceBefore", "6.0");
            qd.SetAttribute("spaceAfter", "3.0");

            // ★ 关键 XSD 约束：QuickStyleDef 必须位于所有 TagDef 之后、其他元素之前
            XmlElement anchor = lastQuick != null ? lastQuick : lastTag;
            if (anchor != null) root.InsertAfter(qd, anchor);
            else root.PrependChild(qd);
            return next;
        }

        private static XmlNode ParseFragment(XmlDocument doc, string ns, string xml)
        {
            XmlDocument tmp = new XmlDocument();
            tmp.XmlResolver = null;
            tmp.LoadXml("<root xmlns:one=\"" + ns + "\">" + xml + "</root>");
            return tmp.DocumentElement.FirstChild != null ? doc.ImportNode(tmp.DocumentElement.FirstChild, true) : null;
        }

        private static bool HasAncestor(XmlElement el, string localName)
        {
            for (XmlNode p = el.ParentNode; p != null; p = p.ParentNode)
                if (p is XmlElement && ((XmlElement)p).LocalName == localName) return true;
            return false;
        }

        private static bool HasSelectedDescendantOe(XmlElement oe)
        {
            XmlNodeList children = oe.GetElementsByTagName("*");
            for (int i = 0; i < children.Count; i++)
            {
                XmlElement c = children[i] as XmlElement;
                if (c == null || c == oe || c.LocalName != "OE") continue;
                string s = c.GetAttribute("selected");
                if (s == "all" || s == "partial" || HasSelectedTextRun(c)) return true;
            }
            return false;
        }

        private static bool HasSelectedTextRun(XmlElement oe)
        {
            for (XmlNode n = oe.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement ce = n as XmlElement;
                if (ce != null && ce.LocalName == "T")
                {
                    string s = ce.GetAttribute("selected");
                    if (s == "all" || s == "partial") return true;
                }
            }
            return false;
        }

        private static bool IsCaretOnlyInOe(XmlDocument doc, string objectId)
        {
            XmlNodeList all = doc.GetElementsByTagName("*");
            for (int i = 0; i < all.Count; i++)
            {
                XmlElement el = all[i] as XmlElement;
                if (el == null || el.LocalName != "OE" || el.GetAttribute("objectID") != objectId) continue;
                bool hasEmptySelected = false;
                bool hasNonEmptySelected = false;
                for (XmlNode n = el.FirstChild; n != null; n = n.NextSibling)
                {
                    XmlElement te = n as XmlElement;
                    if (te == null || te.LocalName != "T") continue;
                    string s = te.GetAttribute("selected");
                    if (s == "all" || s == "partial")
                    {
                        // ★ 中文输入法下 OneNote 空光标常带 <span lang=zh-CN></span>，必须剥掉标签再判空
                        string stripped = WebUtility.HtmlDecode(Regex.Replace(te.InnerText ?? "", @"<[^>]+>", ""));
                        if (string.IsNullOrEmpty(stripped)) hasEmptySelected = true;
                        else hasNonEmptySelected = true;
                    }
                }
                return hasEmptySelected && !hasNonEmptySelected;
            }
            return false;
        }

        private static string ExtractPlainTextFromOe(XmlElement oe)
        {
            StringBuilder sb = new StringBuilder();
            for (XmlNode n = oe.FirstChild; n != null; n = n.NextSibling)
            {
                XmlElement te = n as XmlElement;
                if (te != null && te.LocalName == "T")
                {
                    string raw = Regex.Replace(te.InnerText ?? "", @"\s*[\r\n]+\s*", " ");
                    string stripped = Regex.Replace(raw, @"<[^>]+>", "");
                    sb.Append(WebUtility.HtmlDecode(stripped));
                }
            }
            return sb.ToString();
        }

        private static string EscapeCdata(string s)
        {
            return (s ?? "").Replace("]]>", "]]]]><![CDATA[>");
        }
    }
}
