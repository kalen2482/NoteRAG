using System;
using System.Collections.Generic;
using System.IO;

namespace NoteRAG.App
{
    public class KbNotebook
    {
        public string Name;
        public int Pages;
        public int IndexedPages = -1; // -1 表示尚未从引擎取到分笔记本计数
        public int FailedPages = 0;
        public string Status;   // 已索引 / 有更新
        public string Updated;
    }

    public class KnowledgeStatsResult
    {
        public int Pages;              // 可检索页面数 = 引擎 parse_status 为 completed 的篇数
        public int Notebooks;
        public DateTime LastIndex;
        public List<KbNotebook> Items;

        // 0.5.33 新增：把"本地文件数"和"引擎真实入库数"分开暴露。
        // 旧实现把本地 .md 个数当作"已索引页面"显示，引擎里 0 篇时界面照样显示 300 篇，
        // 直接把排障方向带偏（"明明说建好了，AI 却说看不到"）。
        public int LocalPages;         // 导出目录里的 .md/.markdown 文件数
        public int EngineDocs;         // 引擎内文档总数
        public int IndexedDocs;        // 其中解析成功、可被检索的篇数
        public int FailedDocs;         // 解析失败或取消的篇数
        public bool EngineReachable;   // 是否成功从引擎取到真实数据；false 时上述计数无意义

        // ★ 0.5.34：引擎是否真的注册了检索引擎。
        // false 表示"文档能入库、但索引写不进去、检索永远为空"——此时下面那些
        // completed 计数会全部显示正常，必须先把这个前提摆到台面上。
        public bool RetrievalConfigured = true;

        // 取不到数字时的一句实话：是引擎没就绪、还是当前嵌入模型压根没有对应的库。
        // 不给理由只显示 "—"，用户只能猜。
        public string Hint = "";
        public string ResolvedKbId = "";
        public string PopulatedSiblingKbId = "";
        public string PopulatedSiblingKbName = "";
        public int PopulatedSiblingDocs = 0;

        public KnowledgeStatsResult()
        {
            Items = new List<KbNotebook>();
            LastIndex = DateTime.MinValue;
        }
    }

    /// <summary>
    /// 统计：页面数 / 笔记本数 / 上次索引时间 / 已收录列表。
    /// 主要用本地文件系统统计（笔记本=顶层目录，页面=.md 数）保证可用；引擎文档数作为增强（U-01）。
    /// </summary>
    public class KnowledgeStats
    {
        private StateStore _state;
        internal static string DiagnosticLogPathOverride;

        public static void LogDiagnostic(string message)
        {
            if (string.IsNullOrEmpty(message)) return;
            try
            {
                string path = !string.IsNullOrEmpty(DiagnosticLogPathOverride)
                    ? DiagnosticLogPathOverride
                    : Path.Combine(
                        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"),
                        "kb_stats.log");
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                File.AppendAllText(path,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + message + Environment.NewLine,
                    System.Text.Encoding.UTF8);
            }
            catch { }
        }

        public KnowledgeStats(StateStore st)
        {
            _state = st;
        }

        public int CountNotes(string dir)
        {
            try
            {
                if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return 0;
                string[] f = Directory.GetFiles(dir, "*.md", SearchOption.AllDirectories);
                if (f.Length == 0) f = Directory.GetFiles(dir, "*.markdown", SearchOption.AllDirectories);
                return f.Length;
            }
            catch { return 0; }
        }

        /// <summary>
        /// 统计。
        /// kbNameOrId 传知识库名（不是空串）——旧调用方传 "" 导致引擎分支永不执行，
        /// 界面上所有数字都来自本地文件系统。
        /// </summary>
        public KnowledgeStatsResult Compute(string dir, string kbNameOrId, WeknoraClient client)
        {
            return Compute(dir, kbNameOrId, client, null);
        }

        /// <summary>
        /// 统计。
        /// kbNameOrId 传知识库名或 state 里记录的库 id；
        /// fallbackName 是知识库名（按 id 查不到时用它兜底）；
        /// embeddingModelId 是当前设置的嵌入模型 id —— 有它才能避开"读到旧模型那个库"的坑
        /// （旧库的文档数看着正常，但那批向量是用另一个模型生成的，检索永远打不中）。
        /// </summary>
        public KnowledgeStatsResult Compute(string dir, string kbNameOrId, WeknoraClient client, string fallbackName)
        {
            return Compute(dir, kbNameOrId, client, fallbackName, null);
        }

        public KnowledgeStatsResult Compute(string dir, string kbNameOrId, WeknoraClient client,
            string fallbackName, string embeddingModelId)
        {
            KnowledgeStatsResult r = new KnowledgeStatsResult();
            if (_state != null) r.LastIndex = _state.LastIndexTime;

            // 文件名 → 笔记本。引擎侧 folder_path 常年是空串（历史条目、或引擎没记住目录），
            // 只靠它做归属，四行杯子永远显示"未确认"。这里以本地导出目录为准做反查。
            Dictionary<string, string> notebookByFile = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            List<string> ambiguous = new List<string>();

            // ---- 1) 本地导出目录：统计笔记本/页数，并建文件名索引 ----
            try
            {
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                {
                    string updated = FormatTime(r.LastIndex);
                    string[] subs = Directory.GetDirectories(dir);

                    if (subs.Length == 0)
                    {
                        int n0 = CountMd(dir);
                        r.LocalPages = n0;
                        if (n0 > 0)
                        {
                            KbNotebook nb = new KbNotebook();
                            nb.Name = new DirectoryInfo(dir).Name;
                            nb.Pages = n0;
                            nb.Status = "";
                            nb.Updated = updated;
                            r.Items.Add(nb);
                            IndexFiles(dir, nb.Name, notebookByFile, ambiguous);
                        }
                    }
                    else
                    {
                        for (int i = 0; i < subs.Length; i++)
                        {
                            int n = CountMd(subs[i]);
                            KbNotebook nb = new KbNotebook();
                            nb.Name = new DirectoryInfo(subs[i]).Name;
                            nb.Pages = n;
                            nb.Status = "";
                            nb.Updated = updated;
                            r.Items.Add(nb);
                            r.LocalPages += n;
                            IndexFiles(subs[i], nb.Name, notebookByFile, ambiguous);
                        }
                    }
                }
            }
            catch { }

            // ---- 2) 引擎真实状态：这才是"能不能搜到"的依据 ----
            if (client != null && !string.IsNullOrEmpty(kbNameOrId))
            {
                try
                {
                    List<KbInfo> kbs;
                    if (!client.TryListKnowledgeBases(out kbs))
                    {
                        r.EngineReachable = false;
                        r.Hint = "暂时读不到引擎里的知识库（引擎可能还在启动）。稍后会自动重试。";
                    }
                    else
                    {
                        string kbId = ResolveKb(kbs, kbNameOrId, fallbackName, embeddingModelId, r);
                        r.ResolvedKbId = kbId ?? "";
                        if (string.IsNullOrEmpty(kbId))
                        {
                            r.EngineReachable = false;
                            if (string.IsNullOrEmpty(r.Hint))
                                r.Hint = "还没有建立任何知识库。点下面的「一键索引」即可自动建好。";
                        }
                        else
                        {
                            EngineCapabilities caps = client.GetEngineCapabilities();
                            if (caps.Reachable) r.RetrievalConfigured = caps.RetrievalConfigured;

                            List<KbDocument> docs = null;
                            try { docs = client.ListKnowledge(kbId); }
                            catch
                            {
                                string byName = client.FindKnowledgeBase(fallbackName);
                                if (!string.IsNullOrEmpty(byName) && byName != kbId)
                                {
                                    docs = client.ListKnowledge(byName);
                                    r.ResolvedKbId = byName;
                                }
                            }
                            if (docs != null)
                            {
                                r.EngineReachable = true;
                                r.EngineDocs = docs.Count;
                                Dictionary<string, int> okByNotebook = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                                Dictionary<string, int> failByNotebook = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                                for (int i = 0; i < docs.Count; i++)
                                {
                                    KbDocument doc = docs[i];
                                    if (doc == null) continue;
                                    string status = (doc.ParseStatus ?? "").ToLowerInvariant();
                                    bool ok = status == "completed";
                                    bool bad = status == "failed" || status == "cancelled";
                                    if (ok) r.IndexedDocs++;
                                    else if (bad) r.FailedDocs++;

                                    string nbName = NotebookOf(doc, r.Items, notebookByFile, ambiguous);
                                    if (nbName == null) continue;
                                    if (ok) okByNotebook[nbName] = Get(okByNotebook, nbName) + 1;
                                    else if (bad) failByNotebook[nbName] = Get(failByNotebook, nbName) + 1;
                                }

                                if (r.IndexedDocs == 0 && r.LocalPages > 0 && kbs.Count > 1)
                                {
                                    string baseName = !string.IsNullOrEmpty(fallbackName) ? fallbackName : (!LooksLikeId(kbNameOrId) ? kbNameOrId : "");
                                    for (int k = 0; k < kbs.Count; k++)
                                    {
                                        KbInfo sib = kbs[k];
                                        if (sib == null || string.IsNullOrEmpty(sib.Id) || string.Equals(sib.Id, r.ResolvedKbId, StringComparison.OrdinalIgnoreCase)) continue;
                                        string sn = sib.Name ?? "";
                                        bool sameGroup = string.IsNullOrEmpty(baseName)
                                            || string.Equals(sn, baseName, StringComparison.OrdinalIgnoreCase)
                                            || sn.StartsWith(baseName + " · ", StringComparison.OrdinalIgnoreCase);
                                        if (!sameGroup) continue;
                                        try
                                        {
                                            List<KbDocument> sibDocs = client.ListKnowledge(sib.Id);
                                            if (sibDocs != null && sibDocs.Count > r.PopulatedSiblingDocs)
                                            {
                                                r.PopulatedSiblingDocs = sibDocs.Count;
                                                r.PopulatedSiblingKbId = sib.Id;
                                                r.PopulatedSiblingKbName = sn;
                                            }
                                        }
                                        catch { }
                                    }
                                }

                                for (int i = 0; i < r.Items.Count; i++)
                                {
                                    string name = r.Items[i].Name;
                                    int ok = Get(okByNotebook, name);
                                    int bad = Get(failByNotebook, name);
                                    if (r.IndexedDocs == 0 && r.FailedDocs == 0 && r.LocalPages > 0)
                                    {
                                        r.Items[i].IndexedPages = -1;
                                        r.Items[i].FailedPages = 0;
                                        r.Items[i].Status = "统计待刷新";
                                    }
                                    else
                                    {
                                        r.Items[i].IndexedPages = ok;
                                        r.Items[i].FailedPages = bad;
                                        if (ok == 0 && bad == 0) r.Items[i].Status = "未入库";
                                        else if (bad == 0) r.Items[i].Status = ok < r.Items[i].Pages ? "待增量同步" : "已索引";
                                        else if (ok == 0) r.Items[i].Status = "解析失败";
                                        else r.Items[i].Status = "部分失败";
                                    }
                                }
                            }
                            else
                            {
                                r.EngineReachable = false;
                                r.Hint = "读到了知识库，但取不到里面的笔记列表（引擎可能刚启动）。稍后会自动重试。";
                            }
                        }
                    }
                }
                catch
                {
                    // 引擎不可达：保持 EngineReachable=false，界面显示"未连接"而不是假数字
                    r.EngineReachable = false;
                    if (string.IsNullOrEmpty(r.Hint)) r.Hint = "暂时连不上本机引擎。稍后会自动重试。";
                }
            }

            // ---- 3) 对外主数字只认引擎；取不到就不给数字 ----
            r.Pages = r.EngineReachable ? r.IndexedDocs : 0;
            r.Notebooks = r.Items.Count;
            LogDiagnostic("Compute target=" + (kbNameOrId ?? "") +
                " resolvedKbId=" + r.ResolvedKbId +
                " reachable=" + r.EngineReachable +
                " engineDocs=" + r.EngineDocs +
                " indexedDocs=" + r.IndexedDocs +
                " localPages=" + r.LocalPages +
                " siblingKbId=" + r.PopulatedSiblingKbId +
                " siblingDocs=" + r.PopulatedSiblingDocs);
            return r;
        }

        /// <summary>
        /// 决定"这次该看哪个知识库"。
        /// 顺序：id 命中且模型一致 → 名字 + 当前模型 → 名字（不看模型）→ 空。
        /// 之所以坚持"模型一致优先"：同名库可能绑着上一版嵌入模型，里面那批向量
        /// 跟现在的查询向量不在同一空间，统计看着有 78 篇，检索一条都打不中。
        /// </summary>
        private static string ResolveKb(List<KbInfo> kbs, string target, string fallbackName,
            string embeddingModelId, KnowledgeStatsResult r)
        {
            bool haveModel = !string.IsNullOrEmpty(embeddingModelId);

            if (LooksLikeId(target))
            {
                for (int i = 0; i < kbs.Count; i++)
                {
                    KbInfo kb = kbs[i];
                    if (kb == null || !string.Equals(kb.Id ?? "", target, StringComparison.OrdinalIgnoreCase)) continue;
                    if (!haveModel || string.Equals(kb.EmbeddingModelId ?? "", embeddingModelId, StringComparison.OrdinalIgnoreCase))
                        return kb.Id;
                    break;   // id 还在，但绑的模型换了
                }
            }

            string name = (fallbackName == null ? "" : fallbackName);
            if (name.Length == 0 || LooksLikeId(name)) name = LooksLikeId(target) ? "" : target;
            if (name.Length == 0) return "";

            string mismatchName = null;
            for (int i = 0; i < kbs.Count; i++)
            {
                KbInfo kb = kbs[i];
                if (kb == null || string.IsNullOrEmpty(kb.Id)) continue;
                string n = kb.Name ?? "";
                // 引擎/本程序给同名不同模型的库加过后缀："NoteRAG-OneNote · Qwen3-Embedding-0.6B"
                bool sameName = string.Equals(n, name, StringComparison.OrdinalIgnoreCase) ||
                                n.StartsWith(name + " · ", StringComparison.OrdinalIgnoreCase);
                if (!sameName) continue;
                if (!haveModel || string.Equals(kb.EmbeddingModelId ?? "", embeddingModelId, StringComparison.OrdinalIgnoreCase))
                    return kb.Id;
                if (mismatchName == null) mismatchName = n;
            }

            if (mismatchName != null)
                r.Hint = "现有知识库「" + mismatchName + "」是用别的嵌入模型建的，当前模型的向量还没写进去。" +
                         "点下面的「一键索引」会为新模型单独建一个库并重新索引（旧库保留不动）。";
            return "";
        }

        /// <summary>把某目录下的 .md 文件名登记到笔记本名下；同名文件出现在两个笔记本则记为歧义、不参与匹配。</summary>
        private static void IndexFiles(string dir, string notebook,
            Dictionary<string, string> map, List<string> ambiguous)
        {
            try
            {
                string[] files = Directory.GetFiles(dir, "*.md", SearchOption.AllDirectories);
                if (files.Length == 0) files = Directory.GetFiles(dir, "*.markdown", SearchOption.AllDirectories);
                for (int i = 0; i < files.Length; i++)
                {
                    string key = Path.GetFileName(files[i]);
                    if (string.IsNullOrEmpty(key)) continue;
                    string existing;
                    if (map.TryGetValue(key, out existing))
                    {
                        if (!string.Equals(existing, notebook, StringComparison.OrdinalIgnoreCase) && !ambiguous.Contains(key))
                            ambiguous.Add(key);
                        continue;
                    }
                    map[key] = notebook;
                }
            }
            catch { }
        }

        private static int Get(Dictionary<string, int> map, string key)
        {
            int v;
            return map.TryGetValue(key, out v) ? v : 0;
        }

        private static bool LooksLikeId(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length != 36) return false;
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                bool dashAt = i == 8 || i == 13 || i == 18 || i == 23;
                if (dashAt) { if (c != '-') return false; }
                else if (!((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F'))) return false;
            }
            return true;
        }

        /// <summary>
        /// 把引擎文档归到"笔记本"（本地一级目录）名下。
        /// 依次尝试：folder_path 首段 → 标题里的目录首段 → 用文件名在本地导出目录里反查。
        /// 旧实现只用 folder_path，而引擎里这个字段常年是空串，结果四行笔记本永远"未确认"——
        /// 明明数据都在，却像什么都没对上。只有一个笔记本时仍然全都归它。
        /// </summary>
        private static string NotebookOf(KbDocument doc, List<KbNotebook> items,
            Dictionary<string, string> notebookByFile, List<string> ambiguous)
        {
            string byPath = FirstSegmentOf(doc.FolderPath, items);
            if (byPath != null) return byPath;

            string byTitle = FirstSegmentOf(doc.Title, items);
            if (byTitle != null) return byTitle;

            if (notebookByFile != null && !string.IsNullOrEmpty(doc.FileName) && !ambiguous.Contains(doc.FileName))
            {
                string nb;
                if (notebookByFile.TryGetValue(doc.FileName, out nb)) return nb;
            }

            if (items.Count == 1) return items[0].Name;
            return null;
        }

        /// <summary>取路径/标题的首段，并只在它确实是某个笔记本名时返回。</summary>
        private static string FirstSegmentOf(string path, List<KbNotebook> items)
        {
            if (string.IsNullOrEmpty(path)) return null;
            string normalized = path.Replace('\\', '/').Trim('/');
            if (normalized.Length == 0) return null;
            int slash = normalized.IndexOf('/');
            if (slash < 0) return null;          // 没有目录层级，不能当笔记本名用
            string first = normalized.Substring(0, slash);
            for (int i = 0; i < items.Count; i++)
                if (string.Equals(items[i].Name, first, StringComparison.OrdinalIgnoreCase)) return items[i].Name;
            return null;
        }

        private static int CountMd(string dir)
        {
            try
            {
                string[] f = Directory.GetFiles(dir, "*.md", SearchOption.AllDirectories);
                if (f.Length == 0) f = Directory.GetFiles(dir, "*.markdown", SearchOption.AllDirectories);
                return f.Length;
            }
            catch { return 0; }
        }

        public static string FormatTime(DateTime t)
        {
            if (t == DateTime.MinValue) return "—";
            DateTime today = DateTime.Today;
            if (t.Date == today) return "今天 " + t.ToString("HH:mm");
            if (t.Date == today.AddDays(-1)) return "昨天 " + t.ToString("HH:mm");
            return t.ToString("yyyy-MM-dd HH:mm");
        }
    }

    public enum KbUiPhase
    {
        Idle = 0,
        Indexing = 1,
        Ready = 2,
        Error = 3
    }

    public class KbNotebookSnapshot
    {
        public string Name;
        public int Indexed;
        public int Total;
        public int Failed;
        public string Status;
    }

    public class KbUiSnapshot
    {
        public KbUiPhase Phase;
        public string PhaseKey;
        public string EngineState;
        public int EngineIndexedCount;
        public int LocalExportedCount;
        public int NotebookCount;
        public string LastSyncText;
        public string PillText;
        public string EngineBadgeText;
        public string SubMetaText;
        public string StatusLine;
        public bool ShowProgress;
        public int ProgressPercent;
        public string ProgressText;
        public string SyncButtonText;
        public bool SyncButtonDisabled;
        public List<KbNotebookSnapshot> Notebooks;

        public KbUiSnapshot()
        {
            Notebooks = new List<KbNotebookSnapshot>();
            EngineIndexedCount = -1;
        }
    }

    /// <summary>
    /// 知识库单一状态机：Idle / Indexing / Ready / Error。
    /// 统一驱动顶部状态药丸、知识库主数字、进度条、按钮与状态文案，消除双套状态自相矛盾。
    /// </summary>
    public class KbStateMachine
    {
        private readonly object _sync = new object();
        private KbUiPhase _phase = KbUiPhase.Idle;
        private bool _engineUp;
        private bool _engineStarting;
        private int _engineIndexed = -1;
        private int _localExported = 0;
        private int _notebookCount = 0;
        private DateTime _lastSync = DateTime.MinValue;
        private List<KbNotebookSnapshot> _notebooks = new List<KbNotebookSnapshot>();

        private int _indexDone = 0;
        private int _indexTotal = 0;
        private int _indexPercent = 0;
        private string _indexStageText = "";
        private string _syncSummary = "";
        private string _errorText = "";

        public void UpdateEngine(bool up, bool starting)
        {
            lock (_sync)
            {
                _engineUp = up;
                _engineStarting = starting;
                if (_phase != KbUiPhase.Indexing)
                {
                    if (!up)
                    {
                        _phase = KbUiPhase.Idle;
                        _errorText = "";
                    }
                    else if (_phase == KbUiPhase.Idle && _engineIndexed >= 0)
                    {
                        _phase = KbUiPhase.Ready;
                        _errorText = "";
                    }
                }
            }
        }

        public void BeginIndexing(string stageText)
        {
            lock (_sync)
            {
                _phase = KbUiPhase.Indexing;
                _errorText = "";
                _indexDone = 0;
                _indexTotal = 0;
                _indexPercent = 2;
                _indexStageText = string.IsNullOrEmpty(stageText) ? "正在准备同步索引…" : stageText;
            }
        }

        public void UpdateIndexingProgress(int done, int total, string stageText, int stagePercent, int liveIndexedCount)
        {
            lock (_sync)
            {
                if (_phase != KbUiPhase.Indexing) _phase = KbUiPhase.Indexing;
                _errorText = "";

                if (total > 0) _indexTotal = total;
                if (done >= 0) _indexDone = done;
                if (liveIndexedCount >= 0) _engineIndexed = liveIndexedCount;

                if (_indexTotal > 0)
                {
                    int pct = (int)Math.Round(_indexDone * 100.0 / _indexTotal);
                    if (pct < 1) pct = 1;
                    if (pct > 99) pct = 99;
                    if (pct > _indexPercent) _indexPercent = pct;
                }
                else if (stagePercent >= 0)
                {
                    int bounded = Math.Max(1, Math.Min(99, stagePercent));
                    if (bounded > _indexPercent) _indexPercent = bounded;
                }

                if (!string.IsNullOrWhiteSpace(stageText))
                    _indexStageText = stageText.Trim();
            }
        }

        public void CompleteIndexing(DateTime completedAt, string summary, int indexedCount, bool engineUp)
        {
            lock (_sync)
            {
                _engineUp = engineUp;
                _engineStarting = false;
                if (completedAt != DateTime.MinValue) _lastSync = completedAt;
                _syncSummary = summary ?? "";
                _errorText = "";
                if (indexedCount >= 0) _engineIndexed = indexedCount;
                _indexDone = 0;
                _indexTotal = 0;
                _indexPercent = 0;
                _indexStageText = "";
                _phase = _engineUp ? KbUiPhase.Ready : KbUiPhase.Idle;
            }
        }

        public void CancelIndexing(string summary, bool engineUp)
        {
            lock (_sync)
            {
                _engineUp = engineUp;
                _engineStarting = false;
                _errorText = "";
                _syncSummary = string.IsNullOrEmpty(summary) ? "已取消本次同步" : summary;
                _indexDone = 0;
                _indexTotal = 0;
                _indexPercent = 0;
                _indexStageText = "";
                _phase = (_engineUp && _engineIndexed >= 0) ? KbUiPhase.Ready : KbUiPhase.Idle;
            }
        }

        public void FailIndexing(string errorMessage, bool engineUp)
        {
            lock (_sync)
            {
                _engineUp = engineUp;
                _engineStarting = false;
                _indexDone = 0;
                _indexTotal = 0;
                _indexPercent = 0;
                _indexStageText = "";
                _errorText = string.IsNullOrEmpty(errorMessage) ? "同步未完成" : errorMessage;
                _phase = KbUiPhase.Error;
            }
        }

        public void ApplyStats(KnowledgeStatsResult stats, bool engineUp, bool engineStarting)
        {
            lock (_sync)
            {
                _engineUp = engineUp;
                _engineStarting = engineStarting;
                bool zeroEngineWithLocal = (stats != null && stats.EngineReachable && stats.IndexedDocs == 0 && stats.LocalPages > 0);
                if (stats != null)
                {
                    _localExported = stats.LocalPages;
                    _notebookCount = stats.Notebooks;
                    if (stats.LastIndex != DateTime.MinValue && stats.LastIndex > _lastSync)
                        _lastSync = stats.LastIndex;

                    if (zeroEngineWithLocal)
                        _engineIndexed = -1;
                    else if (stats.EngineReachable)
                        _engineIndexed = stats.IndexedDocs;

                    List<KbNotebookSnapshot> rows = new List<KbNotebookSnapshot>();
                    if (stats.Items != null)
                    {
                        for (int i = 0; i < stats.Items.Count; i++)
                        {
                            KbNotebook it = stats.Items[i];
                            if (it == null) continue;
                            rows.Add(new KbNotebookSnapshot
                            {
                                Name = it.Name ?? "",
                                Indexed = zeroEngineWithLocal ? -1 : (it.IndexedPages >= 0 ? it.IndexedPages : (stats.EngineReachable ? it.Pages : -1)),
                                Total = it.Pages,
                                Failed = zeroEngineWithLocal ? 0 : (it.FailedPages > 0 ? it.FailedPages : (it.Status != null && it.Status.IndexOf("失败", StringComparison.Ordinal) >= 0 ? 1 : 0)),
                                Status = zeroEngineWithLocal ? "统计待刷新" : (string.IsNullOrEmpty(it.Status) ? (stats.EngineReachable ? "已索引" : "待检测") : it.Status)
                            });
                        }
                    }
                    _notebooks = rows;
                }

                // 同步期间严禁切回 Error，也绝不显示「暂时读不到引擎里的知识库」等错误提示
                if (_phase == KbUiPhase.Indexing)
                {
                    _errorText = "";
                    return;
                }

                if (zeroEngineWithLocal)
                {
                    _phase = KbUiPhase.Error;
                    if (!string.IsNullOrEmpty(stats.PopulatedSiblingKbId))
                    {
                        _errorText = "检测到原知识库「" + stats.PopulatedSiblingKbName + "」已有 " +
                            stats.PopulatedSiblingDocs + " 篇，正在校准统计；如未恢复请点「一键增量同步」。";
                    }
                    else
                    {
                        _errorText = !string.IsNullOrEmpty(stats.Hint)
                            ? stats.Hint
                            : ("引擎返回 0 篇（本地已导出 " + stats.LocalPages + " 篇），统计待刷新；稍后会自动重拉，或点击「一键增量同步」。");
                    }
                }
                else if (stats != null && stats.EngineReachable)
                {
                    _phase = KbUiPhase.Ready;
                    _errorText = "";
                }
                else if (!_engineUp)
                {
                    _phase = KbUiPhase.Idle;
                    _errorText = "";
                }
                else if (stats != null)
                {
                    _phase = KbUiPhase.Error;
                    _errorText = string.IsNullOrEmpty(stats.Hint)
                        ? "暂时无法读取引擎中的知识库状态，稍后会自动重试。"
                        : stats.Hint;
                }
            }
        }

        public KbUiSnapshot BuildSnapshot()
        {
            lock (_sync)
            {
                KbUiSnapshot s = new KbUiSnapshot();
                s.Phase = _phase;
                s.PhaseKey = _phase == KbUiPhase.Indexing ? "indexing"
                    : (_phase == KbUiPhase.Ready ? "ready" : (_phase == KbUiPhase.Error ? "error" : "idle"));
                s.EngineState = _engineUp ? "up" : (_engineStarting ? "starting" : "down");
                s.EngineIndexedCount = _engineIndexed;
                s.LocalExportedCount = _localExported;
                s.NotebookCount = _notebookCount;
                s.LastSyncText = FormatSyncLabel(_lastSync);
                for (int i = 0; i < _notebooks.Count; i++) s.Notebooks.Add(_notebooks[i]);

                string syncSuffix = string.IsNullOrEmpty(s.LastSyncText) ? "" : (" · " + s.LastSyncText);

                if (_phase == KbUiPhase.Indexing)
                {
                    s.PillText = _indexTotal > 0 ? ("同步中 " + _indexDone + "/" + _indexTotal) : "同步中…";
                    s.EngineBadgeText = "正在同步索引";
                    s.ShowProgress = true;
                    s.ProgressPercent = _indexPercent;
                    s.ProgressText = string.IsNullOrEmpty(_indexStageText) ? "正在同步索引…" : _indexStageText;
                    s.StatusLine = s.ProgressText;
                    s.SyncButtonText = "正在同步索引…";
                    s.SyncButtonDisabled = true;
                }
                else if (_phase == KbUiPhase.Ready)
                {
                    s.PillText = _engineIndexed >= 0 ? (_engineIndexed + " 篇就绪") : "引擎就绪";
                    s.EngineBadgeText = "离线向量引擎已就绪";
                    s.ShowProgress = false;
                    s.ProgressPercent = 0;
                    s.ProgressText = "";
                    s.StatusLine = !string.IsNullOrEmpty(_syncSummary)
                        ? _syncSummary
                        : "笔记与向量均保存在本机，未改动的页面自动增量跳过。";
                    s.SyncButtonText = "🔄 一键增量同步";
                    s.SyncButtonDisabled = false;
                }
                else if (_phase == KbUiPhase.Error)
                {
                    s.PillText = _engineIndexed >= 0 ? (_engineIndexed + " 篇 · 待刷新") : (_localExported > 0 ? "统计待刷新" : "状态待重试");
                    s.EngineBadgeText = (_engineIndexed < 0 && _localExported > 0) ? "统计待刷新" : "引擎状态待重试";
                    s.ShowProgress = false;
                    s.ProgressPercent = 0;
                    s.ProgressText = "";
                    s.StatusLine = string.IsNullOrEmpty(_errorText) ? "暂时读不到引擎里的知识库，稍后会自动重试。" : _errorText;
                    s.SyncButtonText = "🔄 一键增量同步";
                    s.SyncButtonDisabled = false;
                }
                else
                {
                    s.PillText = _engineStarting
                        ? "启动中…"
                        : (_engineUp ? (_engineIndexed >= 0 ? (_engineIndexed + " 篇就绪") : "引擎就绪") : "引擎未开");
                    s.EngineBadgeText = _engineStarting ? "正在启动引擎…" : (_engineUp ? "离线向量引擎已就绪" : "引擎未启动");
                    s.ShowProgress = false;
                    s.ProgressPercent = 0;
                    s.ProgressText = "";
                    s.StatusLine = _engineStarting
                        ? "正在启动本地向量检索引擎…"
                        : (!string.IsNullOrEmpty(_syncSummary) ? _syncSummary : "笔记与向量均保存在本机，未改动的页面自动增量跳过。");
                    s.SyncButtonText = "🔄 一键增量同步";
                    s.SyncButtonDisabled = false;
                }

                if (_phase == KbUiPhase.Error && _engineIndexed < 0 && _localExported > 0)
                {
                    s.SubMetaText = "篇待刷新（本地导出 " + _localExported + " 篇） · " + _notebookCount + " 个笔记本" + syncSuffix;
                }
                else if (_localExported > 0 && _engineIndexed >= 0 && _engineIndexed != _localExported)
                {
                    s.SubMetaText = "篇引擎已入库（本地导出 " + _localExported + " 篇） · " + _notebookCount + " 个笔记本" + syncSuffix;
                }
                else if (_localExported > 0 && _engineIndexed < 0)
                {
                    s.SubMetaText = "篇引擎未同步（本地导出 " + _localExported + " 篇） · " + _notebookCount + " 个笔记本" + syncSuffix;
                }
                else
                {
                    s.SubMetaText = "篇可检索笔记 · " + _notebookCount + " 个笔记本" + syncSuffix;
                }

                return s;
            }
        }

        private static string FormatSyncLabel(DateTime dt)
        {
            if (dt == DateTime.MinValue) return "";
            if (dt.Date == DateTime.Today) return "今天 " + dt.ToString("HH:mm") + " 同步";
            if (dt.Date == DateTime.Today.AddDays(-1)) return "昨天 " + dt.ToString("HH:mm") + " 同步";
            return dt.ToString("MM-dd HH:mm") + " 同步";
        }
    }
}
