using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace NoteRAG.App
{
    /// <summary>
    /// 记录本地 Markdown 文件与 OneNote 页面之间的稳定映射（含唯一 PageId 与最后修改时间）。
    /// 用于：
    ///   1. 精确来源跳转（按 PageId 直达，彻底消除同名页面/改名歧义）
    ///   2. 实时直读的增量同步（比对 LastModified，未变更页面直接跳过）
    ///   3. Markdown 写回 OneNote 时的冲突检测（比对上次同步的 LastModified）
    /// </summary>
    [DataContract]
    public class PageMapEntry
    {
        [DataMember(Name = "rel_path")] public string RelPath { get; set; }
        [DataMember(Name = "page_id")] public string PageId { get; set; }
        [DataMember(Name = "section_id")] public string SectionId { get; set; }
        [DataMember(Name = "notebook")] public string Notebook { get; set; }
        [DataMember(Name = "section")] public string Section { get; set; }
        [DataMember(Name = "title")] public string Title { get; set; }
        [DataMember(Name = "last_modified")] public string LastModified { get; set; }
        [DataMember(Name = "owner")] public string Owner { get; set; } // "onenote" | "markdown"
    }

    [DataContract]
    internal class PageMapDocument
    {
        [DataMember(Name = "entries")] public List<PageMapEntry> Entries { get; set; }
    }

    public class OneNotePageMap
    {
        private readonly string _path;
        private readonly object _sync = new object();
        private Dictionary<string, PageMapEntry> _byRel = new Dictionary<string, PageMapEntry>(StringComparer.OrdinalIgnoreCase);
        private Dictionary<string, PageMapEntry> _byPageId = new Dictionary<string, PageMapEntry>(StringComparer.OrdinalIgnoreCase);

        public OneNotePageMap()
            : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "page_map.json"))
        {
        }

        public OneNotePageMap(string filePath)
        {
            _path = filePath;
            Load();
        }

        public void Load()
        {
            lock (_sync)
            {
                _byRel.Clear();
                _byPageId.Clear();
                if (string.IsNullOrEmpty(_path) || !File.Exists(_path)) return;
                try
                {
                    DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(PageMapDocument));
                    using (FileStream fs = File.OpenRead(_path))
                    {
                        PageMapDocument doc = ser.ReadObject(fs) as PageMapDocument;
                        if (doc != null && doc.Entries != null)
                        {
                            for (int i = 0; i < doc.Entries.Count; i++)
                            {
                                PageMapEntry e = doc.Entries[i];
                                if (e == null) continue;
                                IndexEntry(e);
                            }
                        }
                    }
                }
                catch { }
            }
        }

        public void Save()
        {
            lock (_sync)
            {
                if (string.IsNullOrEmpty(_path)) return;
                try
                {
                    string dir = Path.GetDirectoryName(_path);
                    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                    PageMapDocument doc = new PageMapDocument();
                    doc.Entries = new List<PageMapEntry>(_byRel.Values);
                    DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(PageMapDocument));
                    string tmp = _path + ".tmp";
                    using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        ser.WriteObject(fs, doc);
                        fs.Flush(true);
                    }
                    if (File.Exists(_path))
                    {
                        try { File.Replace(tmp, _path, _path + ".bak", true); }
                        catch { File.Copy(tmp, _path, true); try { File.Delete(tmp); } catch { } }
                    }
                    else File.Move(tmp, _path);
                }
                catch { }
            }
        }

        public void Upsert(PageMapEntry entry)
        {
            if (entry == null) return;
            lock (_sync)
            {
                IndexEntry(entry);
            }
        }

        public PageMapEntry FindByRelPath(string relPath)
        {
            if (string.IsNullOrEmpty(relPath)) return null;
            string norm = NormalizeRel(relPath);
            lock (_sync)
            {
                PageMapEntry e;
                return _byRel.TryGetValue(norm, out e) ? e : null;
            }
        }

        public PageMapEntry FindByPageId(string pageId)
        {
            if (string.IsNullOrEmpty(pageId)) return null;
            lock (_sync)
            {
                PageMapEntry e;
                return _byPageId.TryGetValue(pageId, out e) ? e : null;
            }
        }

        private static string ExtractGuidPrefix(string id)
        {
            if (string.IsNullOrEmpty(id)) return "";
            int close = id.IndexOf('}');
            if (id[0] == '{' && close > 1) return id.Substring(0, close + 1);
            return "";
        }

        public PageMapEntry FindBySectionPrefix(string pageOrSectionId)
        {
            string prefix = ExtractGuidPrefix(pageOrSectionId);
            if (string.IsNullOrEmpty(prefix)) return null;
            lock (_sync)
            {
                foreach (PageMapEntry e in _byRel.Values)
                {
                    if (e == null || string.IsNullOrEmpty(e.Section)) continue;
                    if ((!string.IsNullOrEmpty(e.SectionId) && e.SectionId.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) ||
                        (!string.IsNullOrEmpty(e.PageId) && e.PageId.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)))
                        return e;
                }
                return null;
            }
        }

        public PageMapEntry ResolveBreadcrumbFallback(string pageId, string title)
        {
            PageMapEntry byId = FindByPageId(pageId);
            if (byId != null && !string.IsNullOrEmpty(byId.Section)) return byId;

            PageMapEntry byPrefix = FindBySectionPrefix(pageId);
            if (byPrefix != null) return byPrefix;

            if (!string.IsNullOrEmpty(title))
            {
                PageMapEntry byTitle = FindUniqueByTitle(title, "", "");
                if (byTitle != null && !string.IsNullOrEmpty(byTitle.Section)) return byTitle;
            }
            return byId;
        }

        public PageMapEntry FindUniqueByTitle(string title, string notebook, string section)
        {
            if (string.IsNullOrEmpty(title)) return null;
            string rawNorm = OneNotePageLocator.NormalizeTitle(title);
            string secNorm = OneNotePageLocator.NormalizeTitle(section);
            if (string.IsNullOrEmpty(rawNorm)) rawNorm = StripExt(title.Trim());
            if (string.IsNullOrEmpty(secNorm)) secNorm = rawNorm;

            lock (_sync)
            {
                List<PageMapEntry> hits = new List<PageMapEntry>();
                foreach (PageMapEntry e in _byRel.Values)
                {
                    string eTitle = OneNotePageLocator.NormalizeTitle(e.Title ?? "");
                    string eFile = OneNotePageLocator.NormalizeTitle(Path.GetFileName(e.RelPath ?? ""));
                    if (string.Equals(eTitle, rawNorm, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(eFile, rawNorm, StringComparison.OrdinalIgnoreCase))
                        hits.Add(e);
                }
                PageMapEntry narrowPage = NarrowByNotebookAndSection(hits, notebook, section);
                if (narrowPage != null) return narrowPage;

                // 兼容"整分区导成一个 .md 文件"的历史副本（如 docker (于 2026-9-2).md）：
                // 按 Section 名反查关联的稳定 SectionId（可用于 NavigateTo 直达该分区）
                List<PageMapEntry> secHits = new List<PageMapEntry>();
                foreach (PageMapEntry e in _byRel.Values)
                {
                    string eSec = OneNotePageLocator.NormalizeTitle(e.Section ?? "");
                    if (string.IsNullOrEmpty(eSec)) continue;
                    if (string.Equals(eSec, rawNorm, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(eSec, secNorm, StringComparison.OrdinalIgnoreCase))
                        secHits.Add(e);
                }
                if (secHits.Count > 0 && !string.IsNullOrEmpty(notebook))
                {
                    List<PageMapEntry> nbSec = new List<PageMapEntry>();
                    for (int i = 0; i < secHits.Count; i++)
                        if (string.Equals(secHits[i].Notebook ?? "", notebook, StringComparison.OrdinalIgnoreCase))
                            nbSec.Add(secHits[i]);
                    if (nbSec.Count > 0) secHits = nbSec;
                }
                string uniqueSectionId = null;
                PageMapEntry sample = null;
                for (int i = 0; i < secHits.Count; i++)
                {
                    string sid = secHits[i].SectionId ?? "";
                    if (string.IsNullOrEmpty(sid)) continue;
                    if (uniqueSectionId == null)
                    {
                        uniqueSectionId = sid;
                        sample = secHits[i];
                    }
                    else if (!string.Equals(uniqueSectionId, sid, StringComparison.OrdinalIgnoreCase))
                    {
                        uniqueSectionId = "";
                        break;
                    }
                }
                if (!string.IsNullOrEmpty(uniqueSectionId) && sample != null)
                {
                    return new PageMapEntry
                    {
                        RelPath = sample.RelPath,
                        PageId = uniqueSectionId,
                        SectionId = uniqueSectionId,
                        Notebook = sample.Notebook,
                        Section = sample.Section,
                        Title = sample.Section
                    };
                }
                return null;
            }
        }

        private static PageMapEntry NarrowByNotebookAndSection(List<PageMapEntry> hits, string notebook, string section)
        {
            if (hits == null || hits.Count == 0) return null;
            if (hits.Count == 1) return hits[0];
            if (!string.IsNullOrEmpty(notebook))
            {
                List<PageMapEntry> nbHits = new List<PageMapEntry>();
                for (int i = 0; i < hits.Count; i++)
                    if (string.Equals(hits[i].Notebook ?? "", notebook, StringComparison.OrdinalIgnoreCase))
                        nbHits.Add(hits[i]);
                if (nbHits.Count == 1) return nbHits[0];
                if (nbHits.Count > 1 && !string.IsNullOrEmpty(section))
                {
                    string secNorm = OneNotePageLocator.NormalizeTitle(section);
                    List<PageMapEntry> secHits = new List<PageMapEntry>();
                    for (int i = 0; i < nbHits.Count; i++)
                    {
                        string eSec = OneNotePageLocator.NormalizeTitle(nbHits[i].Section ?? "");
                        if (string.Equals(eSec, secNorm, StringComparison.OrdinalIgnoreCase))
                            secHits.Add(nbHits[i]);
                    }
                    if (secHits.Count == 1) return secHits[0];
                }
            }
            return null;
        }

        public List<PageMapEntry> AllEntries()
        {
            lock (_sync)
            {
                return new List<PageMapEntry>(_byRel.Values);
            }
        }

        public List<string> ListNotebooks()
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<string> list = new List<string>();
            lock (_sync)
            {
                foreach (PageMapEntry e in _byRel.Values)
                {
                    if (!string.IsNullOrEmpty(e.Notebook) && set.Add(e.Notebook))
                        list.Add(e.Notebook);
                }
            }
            list.Sort(StringComparer.CurrentCultureIgnoreCase);
            return list;
        }

        private void IndexEntry(PageMapEntry e)
        {
            if (!string.IsNullOrEmpty(e.RelPath))
            {
                e.RelPath = NormalizeRel(e.RelPath);
                _byRel[e.RelPath] = e;
            }
            if (!string.IsNullOrEmpty(e.PageId))
                _byPageId[e.PageId] = e;
        }

        public static string NormalizeRel(string rel)
        {
            return (rel ?? "").Replace('\\', '/').TrimStart('/');
        }

        private static string StripExt(string s)
        {
            if (s.EndsWith(".markdown", StringComparison.OrdinalIgnoreCase)) return s.Substring(0, s.Length - 9);
            if (s.EndsWith(".md", StringComparison.OrdinalIgnoreCase)) return s.Substring(0, s.Length - 3);
            return s;
        }
    }
}
