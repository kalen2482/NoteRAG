using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using System.Xml;

namespace NoteRAG.App
{
    // 来源定位信息：把引擎返回的引用映射到「笔记本 / 分区 / 页面名」
    public class SourceInfo
    {
        public string Notebook;   // 笔记本（顶层目录名）
        public string Section;    // 分区 / 文件名（去扩展名）
        public string PageHint;   // 页面提示（本期 = 文件名 / 标题）
        public string RawTitle;   // 引擎返回的原始标题
        public string LocalPath;  // 已校验的本地 Markdown 路径（供 OneNote 页面匹配）
        public string PageId;     // OneNote 稳定页面 ID（存在时直接精确定位，彻底消除同名歧义）
    }

    /// <summary>
    /// 来源解析：把 ChatReference 映射到 SourceInfo。
    /// 导出的 Markdown 不含页面 GUID，唯一可靠线索是文件路径的顶层目录作为「笔记本」。
    /// 采用 best-effort：点击时按文件名在数据目录内反查顶层目录（结果缓存）。
    /// </summary>
    public class SourceResolver
    {
        private string _dataDir;

        public SourceResolver(string dataDir)
        {
            _dataDir = dataDir;
        }

        public SourceInfo Resolve(ChatReference r, string dataDir)
        {
            return Resolve(r, dataDir, null);
        }

        public SourceInfo Resolve(ChatReference r, string dataDir, OneNotePageMap pageMapOverride)
        {
            string dir = string.IsNullOrEmpty(dataDir) ? _dataDir : dataDir;

            SourceInfo info = new SourceInfo();
            string title = "";
            if (r != null)
            {
                if (!string.IsNullOrEmpty(r.Title)) title = r.Title;
                else if (!string.IsNullOrEmpty(r.FileName)) title = Path.GetFileNameWithoutExtension(r.FileName);
            }
            info.RawTitle = title;
            info.PageHint = title;

            if (r != null && !string.IsNullOrEmpty(r.FileName))
                info.Section = Path.GetFileNameWithoutExtension(r.FileName);
            else
                info.Section = title;

            info.Notebook = FindNotebook(dir, r);
            if (r != null && !string.IsNullOrEmpty(r.FileName))
            {
                try
                {
                    string root = Path.GetFullPath(dir);
                    string candidate = Path.IsPathRooted(r.FileName)
                        ? Path.GetFullPath(r.FileName)
                        : Path.GetFullPath(Path.Combine(root, r.FileName.Replace('/', Path.DirectorySeparatorChar)));
                    if (IsInside(root, candidate) && File.Exists(candidate)) info.LocalPath = candidate;
                }
                catch { }
            }

            // 查本地 PageMap 补全精确 PageId 与真实笔记本/分区名
            try
            {
                OneNotePageMap pageMap = pageMapOverride ?? new OneNotePageMap();
                PageMapEntry mapped = null;
                if (!string.IsNullOrEmpty(info.LocalPath) && !string.IsNullOrEmpty(dir))
                {
                    string root = Path.GetFullPath(dir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    if (info.LocalPath.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    {
                        string rel = info.LocalPath.Substring(root.Length + 1);
                        mapped = pageMap.FindByRelPath(rel);
                    }
                }
                if (mapped == null && r != null && !string.IsNullOrEmpty(r.FileName))
                    mapped = pageMap.FindByRelPath(r.FileName);
                if (mapped == null)
                    mapped = pageMap.FindUniqueByTitle(info.PageHint, info.Notebook, info.Section);
                if (mapped != null)
                {
                    if (!string.IsNullOrEmpty(mapped.PageId)) info.PageId = mapped.PageId;
                    if (!string.IsNullOrEmpty(mapped.Notebook)) info.Notebook = mapped.Notebook;
                    if (!string.IsNullOrEmpty(mapped.Section)) info.Section = mapped.Section;
                    if (!string.IsNullOrEmpty(mapped.Title)) info.PageHint = mapped.Title;
                }
            }
            catch { }

            return info;
        }

        private string FindNotebook(string dir, ChatReference r)
        {
            if (r == null || string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return "";
            string key = !string.IsNullOrEmpty(r.FileName) ? r.FileName : r.Title;
            if (string.IsNullOrEmpty(key)) return "";

            try
            {
                string root = Path.GetFullPath(dir);
                string normalized = key.Replace('/', Path.DirectorySeparatorChar)
                    .Replace('\\', Path.DirectorySeparatorChar);

                // Some engine versions return a path relative to the exported-note root.
                // Resolve that exact path first, while rejecting rooted paths and traversal.
                if (Path.IsPathRooted(normalized))
                {
                    string absolute = Path.GetFullPath(normalized);
                    return IsInside(root, absolute) && File.Exists(absolute) ? TopDir(root, absolute) : "";
                }
                if (normalized.IndexOf(':') >= 0) return "";
                if (normalized == ".." || normalized.StartsWith(".." + Path.DirectorySeparatorChar,
                    StringComparison.Ordinal)) return "";
                if (normalized.IndexOf(Path.DirectorySeparatorChar) >= 0)
                {
                    string exact = Path.GetFullPath(Path.Combine(root, normalized));
                    if (!IsInside(root, exact)) return "";
                    if (File.Exists(exact)) return TopDir(root, exact);
                    return "";
                }

                string name = Path.GetFileNameWithoutExtension(normalized);
                if (string.IsNullOrEmpty(name)) return "";
                List<string> hits = new List<string>();
                hits.AddRange(Directory.GetFiles(root, name + ".md", SearchOption.AllDirectories));
                hits.AddRange(Directory.GetFiles(root, name + ".markdown", SearchOption.AllDirectories));

                if (hits.Count == 1) return TopDir(root, hits[0]);
                if (hits.Count > 1) return "同名笔记（无法唯一定位）";
            }
            catch { }
            return "";
        }

        private static bool IsInside(string root, string path)
        {
            string prefix = root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;
            return path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        private static string TopDir(string root, string file)
        {
            try
            {
                string full = Path.GetFullPath(file);
                string r = Path.GetFullPath(root);
                if (!r.EndsWith(Path.DirectorySeparatorChar.ToString()) &&
                    !r.EndsWith(Path.AltDirectorySeparatorChar.ToString()))
                    r += Path.DirectorySeparatorChar;
                if (full.StartsWith(r, StringComparison.OrdinalIgnoreCase))
                {
                    string rel = full.Substring(r.Length);
                    int slash = rel.IndexOf('\\');
                    if (slash > 0) return rel.Substring(0, slash);
                }
            }
            catch { }
            return "";
        }
    }

    /// <summary>
    /// 从 OneNote GetHierarchy XML 中定位要跳转的目标。
    ///
    /// ★ 0.5.38 重写：旧实现只拿引擎 Title 去匹配 OneNote 的「页面(Page)」节点，
    /// 一旦 Title 不等于某个具体页名就永远匹配不上 —— 而本产品导出是「一个 .one 分区
    /// 导成一个 .md」，所以引擎 knowledge_filename 去扩展名其实是「分区名」，
    /// knowledge_title 又常常等于分区名或首页标题，都未必等于某个 Page 节点的 name。
    /// 结果就是"胶囊能点、OneNote 却不跳"。
    ///
    /// 新逻辑：优先按页面名匹配；页面匹配不上时，再依次用「文件名(分区名)」去匹配
    /// 页面名、以及去匹配「分区(Section)」节点本身（分区级跳转对用户同样可用）。
    /// 唯一性收窄仍保留"只在收窄后仍有结果时才采用"的安全规则，避免误删唯一项。
    /// </summary>
    public static class OneNotePageLocator
    {
        public static string FindPageId(string hierarchyXml, SourceInfo source)
        {
            if (string.IsNullOrEmpty(hierarchyXml) || source == null) return "";
            string primary = NormalizeTitle(source.PageHint);
            if (primary.Length == 0) primary = NormalizeTitle(source.RawTitle);
            string alt = NormalizeTitle(source.Section);   // 文件名去扩展名 = 分区名（或页面名），作兜底匹配键
            if (primary.Length == 0 && alt.Length == 0) return "";
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.LoadXml(hierarchyXml);

                List<XmlElement> pages = new List<XmlElement>();
                List<XmlElement> sections = new List<XmlElement>();
                XmlNodeList nodes = doc.GetElementsByTagName("*");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement e = nodes[i] as XmlElement;
                    if (e == null || IsDeletedNode(e)) continue;
                    if (e.LocalName == "Page") pages.Add(e);
                    else if (e.LocalName == "Section") sections.Add(e);
                }

                // 候选页面：先用 primary(title)，再用 alt(分区/文件名)
                List<XmlElement> pageHits = MatchByName(pages, primary);
                if (pageHits.Count == 0 && alt.Length > 0 && !string.Equals(primary, alt, StringComparison.OrdinalIgnoreCase))
                    pageHits = MatchByName(pages, alt);

                // 候选分区（兜底）：页面没命中时，再尝试 primary / alt 命中 Section 名
                List<XmlElement> sectionHits = new List<XmlElement>();
                if (pageHits.Count == 0)
                {
                    sectionHits = MatchByName(sections, primary);
                    if (sectionHits.Count == 0 && alt.Length > 0 && !string.Equals(primary, alt, StringComparison.OrdinalIgnoreCase))
                        sectionHits = MatchByName(sections, alt);
                }

                // 唯一页面 → 直接返回
                if (pageHits.Count == 1) return Attr(pageHits[0], "ID");
                // 无唯一页面但有唯一分区 → 退而打开该分区
                if (pageHits.Count == 0 && sectionHits.Count == 1) return Attr(sectionHits[0], "ID");

                // 多个候选：用 Notebook / Section 祖先线索收窄（只在收窄后仍有结果时才采用）
                if (pageHits.Count > 1)
                {
                    List<XmlElement> narrowed = ApplyAncestorFilter(pageHits, source);
                    if (narrowed.Count == 1) return Attr(narrowed[0], "ID");
                }
                if (sectionHits.Count > 1)
                {
                    List<XmlElement> narrowed = ApplyAncestorFilter(sectionHits, source);
                    if (narrowed.Count == 1) return Attr(narrowed[0], "ID");
                }
                return "";
            }
            catch { return ""; }
        }

        private static bool IsDeletedNode(XmlElement node)
        {
            for (XmlNode p = node; p != null; p = p.ParentNode)
            {
                XmlElement e = p as XmlElement;
                if (e == null) continue;
                if (string.Equals(Attr(e, "isInRecycleBin"), "true", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(Attr(e, "isDeletedPages"), "true", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        private static List<XmlElement> MatchByName(List<XmlElement> nodes, string name)
        {
            List<XmlElement> r = new List<XmlElement>();
            if (name.Length == 0) return r;
            for (int i = 0; i < nodes.Count; i++)
                if (string.Equals(NormalizeTitle(Attr(nodes[i], "name")), name, StringComparison.OrdinalIgnoreCase)) r.Add(nodes[i]);
            return r;
        }

        /// <summary>按 Notebook / Section 祖先线索收窄；任一过滤若会让结果变 0 则忽略，避免误删唯一项。</summary>
        private static List<XmlElement> ApplyAncestorFilter(List<XmlElement> nodes, SourceInfo source)
        {
            List<XmlElement> cur = nodes;
            if (!string.IsNullOrEmpty(source.Notebook) && source.Notebook != "同名笔记（无法唯一定位）")
            {
                List<XmlElement> f = FilterByAncestor(cur, "Notebook", source.Notebook);
                if (f.Count > 0) cur = f;
            }
            if (!string.IsNullOrEmpty(source.Section))
            {
                string normSec = NormalizeTitle(source.Section);
                List<XmlElement> f = FilterByAncestor(cur, "Section", normSec);
                if (f.Count > 0) cur = f;
            }
            return cur;
        }

        private static List<XmlElement> FilterByAncestor(List<XmlElement> nodes, string localName, string name)
        {
            List<XmlElement> result = new List<XmlElement>();
            for (int i = 0; i < nodes.Count; i++)
            {
                if (HasAncestorNamed(nodes[i], localName, name)) result.Add(nodes[i]);
            }
            return result;
        }

        private static bool HasAncestorNamed(XmlElement node, string localName, string name)
        {
            for (XmlNode p = node.ParentNode; p != null; p = p.ParentNode)
            {
                XmlElement e = p as XmlElement;
                if (e != null && e.LocalName == localName &&
                    string.Equals(NormalizeTitle(Attr(e, "name")), name, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        /// <summary>规范化匹配键：去 .md/.markdown 后缀、剥离 OneNote 备份日期后缀「(于 2026-8-31)」、折叠空白。</summary>
        public static string NormalizeTitle(string raw)
        {
            string t = (raw ?? "").Trim();
            if (t.Length == 0) return "";
            if (t.EndsWith(".markdown", StringComparison.OrdinalIgnoreCase)) t = t.Substring(0, t.Length - 9);
            else if (t.EndsWith(".md", StringComparison.OrdinalIgnoreCase)) t = t.Substring(0, t.Length - 3);
            t = Regex.Replace(t, @"\s*[（(]\s*(?:于|On)\s*\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\s*[)）]\s*$", "", RegexOptions.IgnoreCase);
            t = Regex.Replace(t, @"\s+", " ");
            return t.Trim();
        }

        private static string Attr(XmlElement element, string name)
        {
            return element.HasAttribute(name) ? element.GetAttribute(name) : "";
        }
    }

    public static class SourceNavigationDispatcher
    {
        public static bool Execute(SourceInfo info, Func<SourceInfo, string> tryLocal,
            Func<SourceInfo, string> tryBridge, Func<SourceInfo, bool> comFallback)
        {
            if (info != null && tryLocal != null)
            {
                string localResult = tryLocal(info);
                if (string.IsNullOrEmpty(localResult)) return true;
            }
            if (info != null && tryBridge != null)
            {
                string bridgeResult = tryBridge(info);
                if (string.IsNullOrEmpty(bridgeResult)) return true;
            }
            return comFallback != null && comFallback(info);
        }
    }
}
