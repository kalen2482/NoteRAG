using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace NoteRAG.App
{
    // 数据接入：把指定目录下的 Markdown（来自 OneNote 导出）灌入 WeKnora 知识库。
    // 关键：上传成功只代表"文件收到"，不代表"处理成功"——必须回查引擎的真实处理状态
    // （parse_status），只有 completed 才计入成功；failed/cancelled/超时都写入失败明细。
    public class IngestService
    {
        private AppSettings _settings;
        private WeknoraClient _client;
        private StateStore _state;

        // 单篇文档等待处理完成的轮询与并发窗口参数（自适应短轮询 + 滑动窗口流水线）。
        private const int PollTimeoutMs = 180000; // 3 分钟
        private const int MinPollDelayMs = 150;
        private const int MaxPollDelayMs = 1000;

        private enum WorkKind
        {
            UploadNewOrUpdated = 0,
            ReparseRebuild = 1,
            AwaitExisting = 2
        }

        private sealed class PendingWorkItem
        {
            public WorkKind Kind;
            public string FilePath;
            public string FileName;
            public string RelativePath;
            public string ExistingId;
            public List<KbDocument> OldDocs;
        }

        private sealed class InFlightDoc
        {
            public PendingWorkItem Work;
            public string KnowledgeId;
            public bool RetriedReparse;
            public int ConsecutiveErrors;
            public string LastErrorMessage = "";
            public Stopwatch Started;
        }

        // ★ 0.5.34：强制重建。
        // 增量索引靠"文件 MD5 没变就跳过"，但"文件没变"不等于"引擎里真有可检索的索引"：
        // 一旦历史上出现过检索仓储未注册（索引被静默丢弃）、或库里的向量被清空，
        // 文件哈希仍然完全一致 → 永远跳过 → 用户怎么点索引都好不了。
        // 置为 true 时改为对每篇已存在的文档调用 reparse，让引擎重走一遍解析+写索引。
        public bool ForceRebuild;

        public IngestService(AppSettings s, WeknoraClient client)
            : this(s, client, null) { }

        public IngestService(AppSettings s, WeknoraClient client, StateStore state)
        {
            _settings = s;
            _client = client;
            _state = state;
        }

        /// <summary>
        /// 进度回调 + 取消 + 失败明细。
        /// Stage0 扫描为真实阶段；Stage1(0~90%) 上传并等待每篇文档处理完成；
        /// Stage2(90~100%) 收尾。每篇文档以引擎回查到的真实 parse_status 判定成败。
        /// </summary>
        public IngestResult IngestDirectory(string dir, string kbId, IngestProgressHandler onProgress, CancellationToken cancel)
        {
            IngestResult result = new IngestResult();
            Stopwatch sw = Stopwatch.StartNew();

            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
                throw new DirectoryNotFoundException("目录不存在: " + dir);

            // 阶段 0：扫描（真实阶段）
            Report(onProgress, 0, 0, "", 0, "正在扫描 OneNote 笔记本…", 0);
            List<string> found = new List<string>();
            found.AddRange(Directory.GetFiles(dir, "*.md", SearchOption.AllDirectories));
            found.AddRange(Directory.GetFiles(dir, "*.markdown", SearchOption.AllDirectories));
            found.Sort(StringComparer.OrdinalIgnoreCase);
            string[] files = found.ToArray();
            result.Total = files.Length;
            Report(onProgress, 0, files.Length, "", 0, "正在扫描 OneNote 笔记本…", 0);

            if (files.Length == 0)
            {
                Report(onProgress, 0, 0, "", 2, "正在生成检索索引…", 100);
                sw.Stop();
                result.Seconds = sw.Elapsed.TotalSeconds;
                return result;
            }

            if (cancel.IsCancellationRequested)
            {
                result.Cancelled = true;
                sw.Stop();
                result.Seconds = sw.Elapsed.TotalSeconds;
                return result;
            }
            if (_client == null) throw new InvalidOperationException("索引服务客户端未初始化");

            string fingerprint = EmbeddingFingerprint(_settings);
            bool rebuildVectors = ForceRebuild ||
                (_state != null && !string.Equals(_state.EmbeddingFingerprint ?? "", fingerprint, StringComparison.Ordinal));

            // 从引擎读取现有条目，按相对目录+文件名匹配；路径为空的历史条目只在
            // 名称唯一时作为兼容项，不对有歧义的旧数据执行删除。
            List<KbDocument> existing = _client.ListKnowledge(kbId);
            Dictionary<string, List<KbDocument>> byPath = new Dictionary<string, List<KbDocument>>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, List<KbDocument>> byName = new Dictionary<string, List<KbDocument>>(StringComparer.OrdinalIgnoreCase);
            for (int d = 0; d < existing.Count; d++)
            {
                KbDocument doc = existing[d];
                if (doc == null || string.IsNullOrEmpty(doc.Id)) continue;
                string name = string.IsNullOrEmpty(doc.FileName) ? doc.FileNameAlt : doc.FileName;
                if (string.IsNullOrEmpty(name)) continue;
                AddIndex(byName, name, doc);
                string path = JoinRelative(doc.FolderPath, name);
                AddIndex(byPath, path, doc);
            }

            // 阶段 1：预筛未变更文档 + 滑动窗口流水线并发入库（映射 0%~90%）
            int ok = 0;
            List<PendingWorkItem> workQueue = new List<PendingWorkItem>();
            for (int i = 0; i < files.Length; i++)
            {
                if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }

                string f = files[i];
                string fileName = Path.GetFileName(f);
                string relativePath = MakeRelativePath(dir, f);
                string hash = ComputeMd5(f);

                List<KbDocument> matches;
                if (!byPath.TryGetValue(relativePath, out matches) &&
                    (relativePath.IndexOf('/') >= 0 || !byName.TryGetValue(fileName, out matches) || matches.Count != 1)) matches = null;
                List<KbDocument> oldDocs = matches == null ? new List<KbDocument>() : new List<KbDocument>(matches);
                KbDocument sameVersion = null;
                for (int m = 0; oldDocs.Count > m; m++)
                {
                    if (string.Equals(oldDocs[m].FileHash, hash, StringComparison.OrdinalIgnoreCase) &&
                        (sameVersion == null || string.Equals(oldDocs[m].ParseStatus, "completed", StringComparison.OrdinalIgnoreCase)))
                        sameVersion = oldDocs[m];
                }

                if (sameVersion != null)
                {
                    string sameStatus = sameVersion.ParseStatus == null ? "" : sameVersion.ParseStatus.ToLowerInvariant();
                    if (sameStatus == "completed" && !rebuildVectors)
                    {
                        if (oldDocs.Count > 1)
                        {
                            for (int dup = 0; dup < oldDocs.Count; dup++)
                            {
                                if (oldDocs[dup].Id == sameVersion.Id) continue;
                                try { _client.DeleteKnowledge(oldDocs[dup].Id); } catch { }
                            }
                        }
                        result.Skipped++;
                        ok++;
                        continue;
                    }
                    if (sameStatus == "completed" && rebuildVectors)
                    {
                        workQueue.Add(new PendingWorkItem
                        {
                            Kind = WorkKind.ReparseRebuild,
                            FilePath = f,
                            FileName = fileName,
                            RelativePath = relativePath,
                            ExistingId = sameVersion.Id,
                            OldDocs = oldDocs
                        });
                        continue;
                    }
                    workQueue.Add(new PendingWorkItem
                    {
                        Kind = WorkKind.AwaitExisting,
                        FilePath = f,
                        FileName = fileName,
                        RelativePath = relativePath,
                        ExistingId = sameVersion.Id,
                        OldDocs = oldDocs
                    });
                    continue;
                }

                workQueue.Add(new PendingWorkItem
                {
                    Kind = WorkKind.UploadNewOrUpdated,
                    FilePath = f,
                    FileName = fileName,
                    RelativePath = relativePath,
                    OldDocs = oldDocs
                });
            }

            if (result.Skipped > 0 && !result.Cancelled)
            {
                double skipPct = 90.0 * result.Skipped / files.Length;
                Report(onProgress, result.Skipped, files.Length, "", 1,
                    "已跳过 " + result.Skipped + " 篇未变更笔记，准备同步剩余 " + workQueue.Count + " 篇…", skipPct);
            }

            int maxInFlight = ResolveConcurrency(_settings);
            List<InFlightDoc> inFlight = new List<InFlightDoc>();
            int nextIdx = 0;
            int settledInPipeline = 0;
            int pollDelayMs = MinPollDelayMs;
            Stopwatch pipeSw = Stopwatch.StartNew();

            while (!result.Cancelled && (nextIdx < workQueue.Count || inFlight.Count > 0))
            {
                if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }

                // 1) 尽量填满并发窗口
                while (nextIdx < workQueue.Count && inFlight.Count < maxInFlight)
                {
                    if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }

                    PendingWorkItem w = workQueue[nextIdx++];
                    int curDone = result.Skipped + settledInPipeline + 1;
                    double pct = 90.0 * (result.Skipped + settledInPipeline) / files.Length;
                    string eta = FormatThroughputEta(settledInPipeline, workQueue.Count, pipeSw.Elapsed.TotalSeconds);
                    Report(onProgress, Math.Min(files.Length, curDone), files.Length, w.FileName, 1,
                        "正在并发向量化笔记" + eta + "…", pct);

                    if (w.Kind == WorkKind.AwaitExisting)
                    {
                        inFlight.Add(new InFlightDoc
                        {
                            Work = w,
                            KnowledgeId = w.ExistingId,
                            Started = Stopwatch.StartNew()
                        });
                    }
                    else if (w.Kind == WorkKind.ReparseRebuild)
                    {
                        try
                        {
                            _client.ReparseKnowledge(w.ExistingId);
                            inFlight.Add(new InFlightDoc
                            {
                                Work = w,
                                KnowledgeId = w.ExistingId,
                                Started = Stopwatch.StartNew()
                            });
                        }
                        catch (Exception ex)
                        {
                            if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }
                            settledInPipeline++;
                            AddFailure(result, w.FileName, "重新生成嵌入向量失败：" + ex.Message);
                        }
                    }
                    else
                    {
                        try
                        {
                            string knowledgeId = _client.UploadMarkdown(w.FilePath, kbId, w.RelativePath, cancel);
                            if (string.IsNullOrEmpty(knowledgeId))
                            {
                                settledInPipeline++;
                                AddFailure(result, w.FileName, "上传成功但引擎未返回文档 ID，无法确认处理结果");
                            }
                            else if (cancel.IsCancellationRequested)
                            {
                                try { _client.DeleteKnowledge(knowledgeId); } catch { }
                                result.Cancelled = true;
                                break;
                            }
                            else
                            {
                                inFlight.Add(new InFlightDoc
                                {
                                    Work = w,
                                    KnowledgeId = knowledgeId,
                                    Started = Stopwatch.StartNew()
                                });
                            }
                        }
                        catch (Exception ex)
                        {
                            if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }
                            settledInPipeline++;
                            AddFailure(result, w.FileName, ex.Message);
                        }
                    }
                }
                if (result.Cancelled || inFlight.Count == 0) continue;

                // 2) 轮询窗口中全部在途文档的状态
                bool anyProgress = false;
                for (int p = inFlight.Count - 1; p >= 0; p--)
                {
                    if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }
                    InFlightDoc item = inFlight[p];
                    DocStatus st;
                    try
                    {
                        st = _client.GetDocumentStatus(item.KnowledgeId, cancel);
                        if (string.IsNullOrEmpty(st.ErrorMessage)) item.ConsecutiveErrors = 0;
                        else
                        {
                            item.ConsecutiveErrors++;
                            item.LastErrorMessage = st.ErrorMessage;
                        }
                    }
                    catch (Exception ex)
                    {
                        if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }
                        st = new DocStatus();
                        st.ErrorMessage = ex.Message;
                        item.LastErrorMessage = ex.Message;
                        item.ConsecutiveErrors++;
                    }

                    string ps = (st.ParseStatus ?? "").ToLowerInvariant();
                    if (ps == "completed")
                    {
                        anyProgress = true;
                        inFlight.RemoveAt(p);
                        settledInPipeline++;
                        ok++;

                        if (item.Work.Kind == WorkKind.ReparseRebuild)
                        {
                            result.Updated++;
                        }
                        else if (item.Work.Kind == WorkKind.AwaitExisting)
                        {
                            if (item.RetriedReparse) result.Retried++;
                            else result.Skipped++;
                        }
                        else
                        {
                            if (item.Work.OldDocs == null || item.Work.OldDocs.Count == 0) result.Added++;
                            else
                            {
                                result.Updated++;
                                for (int old = 0; old < item.Work.OldDocs.Count; old++)
                                {
                                    if (item.Work.OldDocs[old].Id == item.KnowledgeId) continue;
                                    try { _client.DeleteKnowledge(item.Work.OldDocs[old].Id); }
                                    catch (Exception ex) { AddFailure(result, item.Work.FileName, "新版已入库，但旧版本清理失败：" + ex.Message); }
                                }
                            }
                        }

                        // 每 50 篇或首篇完成即落盘断点，中途取消后再次同步可跳过已入库文档
                        if (_state != null && (settledInPipeline == 1 || (settledInPipeline % 50) == 0))
                        {
                            try
                            {
                                _state.EmbeddingFingerprint = fingerprint;
                                _state.LastIndexTime = DateTime.Now;
                                _state.Save();
                            }
                            catch { }
                        }

                        int totalDone = result.Skipped + settledInPipeline;
                        double donePct = 90.0 * totalDone / files.Length;
                        string eta = FormatThroughputEta(settledInPipeline, workQueue.Count, pipeSw.Elapsed.TotalSeconds);
                        Report(onProgress, Math.Min(files.Length, totalDone), files.Length, item.Work.FileName, 1,
                            "已向量化 " + totalDone + "/" + files.Length + eta, donePct);
                        continue;
                    }

                    if ((ps == "failed" || ps == "cancelled") && item.Work.Kind == WorkKind.AwaitExisting && !item.RetriedReparse)
                    {
                        item.RetriedReparse = true;
                        anyProgress = true;
                        try
                        {
                            _client.ReparseKnowledge(item.KnowledgeId);
                            item.Started.Restart();
                            item.ConsecutiveErrors = 0;
                            continue;
                        }
                        catch (Exception ex)
                        {
                            if (cancel.IsCancellationRequested) { result.Cancelled = true; break; }
                            st.ErrorMessage = ex.Message;
                        }
                    }

                    string failState = ps;
                    if (failState != "failed" && failState != "cancelled")
                    {
                        if (item.ConsecutiveErrors >= 3)
                        {
                            failState = "unreachable";
                            st.ParseStatus = failState;
                            if (string.IsNullOrEmpty(st.ErrorMessage)) st.ErrorMessage = item.LastErrorMessage;
                        }
                        else if (item.Started.ElapsedMilliseconds >= PollTimeoutMs)
                        {
                            failState = "timeout";
                            st.ParseStatus = failState;
                        }
                    }

                    if (failState == "failed" || failState == "cancelled" || failState == "timeout" || failState == "unreachable")
                    {
                        anyProgress = true;
                        inFlight.RemoveAt(p);
                        settledInPipeline++;
                        AddFailure(result, item.Work.FileName, FailureReason(failState, st));
                    }
                }
                if (result.Cancelled) break;

                if (anyProgress)
                {
                    pollDelayMs = MinPollDelayMs;
                }
                else if (inFlight.Count > 0 && (nextIdx >= workQueue.Count || inFlight.Count >= maxInFlight))
                {
                    if (cancel.WaitHandle.WaitOne(pollDelayMs))
                    {
                        result.Cancelled = true;
                        break;
                    }
                    pollDelayMs = NextPollDelayMs(pollDelayMs);
                }
            }

            if (result.Cancelled && inFlight.Count > 0)
            {
                for (int c = 0; c < inFlight.Count; c++)
                {
                    InFlightDoc orphan = inFlight[c];
                    if (orphan != null && orphan.Work != null &&
                        orphan.Work.Kind == WorkKind.UploadNewOrUpdated &&
                        !string.IsNullOrEmpty(orphan.KnowledgeId))
                    {
                        try { _client.DeleteKnowledge(orphan.KnowledgeId); } catch { }
                    }
                }
            }

            result.Ok = ok;

            // ★ 0.5.33：指纹不再要求"全量成功才写"。
            // 旧条件 `Failures.Count == 0 && Ok == files.Length` 意味着只要有一篇笔记永久失败
            // （引擎不支持的语法、超大文件、超时），指纹就永远不更新；下一轮 rebuildVectors 恒为真，
            // 对所有文档 ReparseKnowledge 并逐篇等 3 分钟——索引时间与嵌入费用随笔记数线性爆炸。
            // 正确语义：本轮确实用当前嵌入配置成功写入了向量，就记录指纹；失败的文档仍然
            // 会因为 parse_status 非 completed 在下一轮被重试，不会漏。
            if (_state != null && !result.Cancelled && result.Ok > 0)
            {
                _state.EmbeddingFingerprint = fingerprint;
                _state.LastIndexTime = DateTime.Now;
                _state.Save();
            }

            // 阶段 2：生成索引（映射 90%~100%）
            if (!result.Cancelled)
                Report(onProgress, files.Length, files.Length, "", 2, "正在生成检索索引…", 100);

            sw.Stop();
            result.Seconds = sw.Elapsed.TotalSeconds;
            return result;
        }

        public static string EmbeddingFingerprint(AppSettings settings)
        {
            if (settings == null) return "";
            bool local = settings.UseLocalEmbedding;
            string baseUrl = local ? settings.LocalEmbeddingBaseUrl :
                (string.IsNullOrWhiteSpace(settings.EmbeddingApiBase) ? settings.LlmApiBase : settings.EmbeddingApiBase);
            string raw = (local ? "local-qwen3-llama.cpp\n" : "remote\n") + (baseUrl ?? "").Trim().TrimEnd('/') + "\n" +
                (settings.EmbeddingModel ?? "").Trim() + "\n" + settings.EmbeddingDimension;
            using (SHA256 sha = SHA256.Create())
            {
                byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(raw));
                StringBuilder hex = new StringBuilder(bytes.Length * 2);
                for (int i = 0; i < bytes.Length; i++) hex.Append(bytes[i].ToString("x2"));
                return hex.ToString();
            }
        }

        private static void AddIndex(Dictionary<string, List<KbDocument>> map, string key, KbDocument doc)
        {
            List<KbDocument> values;
            if (!map.TryGetValue(key, out values)) { values = new List<KbDocument>(); map[key] = values; }
            values.Add(doc);
        }

        private static string JoinRelative(string folder, string name)
        {
            if (!string.IsNullOrEmpty(name) && (name.IndexOf('/') >= 0 || name.IndexOf('\\') >= 0))
                return name.Replace('\\', '/').TrimStart('/');
            return ((folder ?? "").Trim('/', '\\') + "/" + (name ?? "").TrimStart('/', '\\')).Trim('/');
        }

        private static string MakeRelativePath(string root, string file)
        {
            string prefix = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string full = Path.GetFullPath(file);
            if (full.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return full.Substring(prefix.Length).Replace('\\', '/');
            return Path.GetFileName(file);
        }

        private static string ComputeMd5(string file)
        {
            using (MD5 md5 = MD5.Create())
            using (FileStream stream = File.OpenRead(file))
            {
                byte[] hash = md5.ComputeHash(stream);
                StringBuilder text = new StringBuilder(hash.Length * 2);
                for (int i = 0; i < hash.Length; i++) text.Append(hash[i].ToString("x2"));
                return text.ToString();
            }
        }

        internal static int ResolveConcurrency(AppSettings settings)
        {
            if (settings != null && !settings.UseLocalEmbedding) return 6;
            if (LocalEmbeddingSetup.IsQwenSelected(settings)) return 2;
            return Math.Max(2, Math.Min(4, Environment.ProcessorCount / 2));
        }

        internal static int NextPollDelayMs(int currentDelayMs)
        {
            if (currentDelayMs < 150) return 150;
            if (currentDelayMs < 250) return 250;
            if (currentDelayMs < 400) return 400;
            if (currentDelayMs < 700) return 700;
            return MaxPollDelayMs;
        }

        internal static string FormatThroughputEta(int processed, int total, double elapsedSec)
        {
            if (processed < 3 || elapsedSec < 1.0 || total <= processed) return "";
            double rate = processed / elapsedSec;
            if (rate <= 0.01) return "";
            int remainSec = (int)Math.Ceiling((total - processed) / rate);
            string etaText = remainSec >= 90
                ? ("约 " + Math.Max(1, (int)Math.Round(remainSec / 60.0)) + " 分钟")
                : ("约 " + Math.Max(1, remainSec) + " 秒");
            return "（" + rate.ToString("0.0", CultureInfo.InvariantCulture) + " 篇/秒 · 预计剩余 " + etaText + "）";
        }

        // 把引擎的真实终态翻译成用户可读的失败原因。
        private static string FailureReason(string parseStatus, DocStatus st)
        {
            string em = st.ErrorMessage == null ? "" : st.ErrorMessage.Trim();
            if (parseStatus == "timeout")
            {
                string tail = em.Length > 0 ? ("，最后错误：" + em) : "";
                return "超时未完成（等待 " + (PollTimeoutMs / 1000) + " 秒仍未处理完" + tail + "）";
            }
            if (parseStatus == "cancelled")
                return em.Length > 0 ? ("引擎标记为已取消：" + em) : "引擎标记为已取消";
            if (parseStatus == "failed")
                return em.Length > 0 ? em : "引擎处理失败";
            if (parseStatus == "unreachable")
                return "连续多次无法查询引擎处理状态" + (em.Length > 0 ? "：" + em : "");
            return em.Length > 0 ? em : ("未确认的处理状态：" + parseStatus);
        }

        private static void AddFailure(IngestResult result, string fileName, string reason)
        {
            IngestFailure fail = new IngestFailure();
            fail.FileName = fileName;
            fail.Reason = reason;
            result.Failures.Add(fail);
        }

        private static void Report(IngestProgressHandler h, int done, int total, string file, int stage, string text, double pct)
        {
            if (h == null) return;
            IngestProgress p = new IngestProgress();
            p.Done = done;
            p.Total = total;
            p.CurrentFile = file;
            p.Stage = stage;
            p.StageText = text;
            p.Percent = pct;
            h(p);
        }
    }
}
