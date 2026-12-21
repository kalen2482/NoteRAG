using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace NoteRAG.App
{
    public sealed class LocalEmbeddingProgress
    {
        public string Stage;
        public string Message;
        public double Percent;
        public bool CanCancel;
    }

    public delegate void LocalEmbeddingProgressHandler(LocalEmbeddingProgress progress);

    /// <summary>
    /// 管理本机向量模型（默认内置 BGE-Base-zh-v1.5，开箱离线可用；同时支持可选下载高精度 Qwen3-Embedding-0.6B）。
    /// 运行时与下载的模型均保存在当前用户目录，不污染 Program Files。
    /// </summary>
    public static class LocalEmbeddingSetup
    {
        public const string DefaultBundledModelName = "bge-base-zh-v1.5";
        public const int DefaultBundledDimension = 768;
        public const string QwenModelName = "Qwen3-Embedding-0.6B";
        public const int QwenDimension = 1024;

        private const string BgeFileName = "bge-base-zh-v1.5-q8_0.gguf";
        private const string BgeSha256 = "893a0f07100c135b35196fc95058f5933c3435905b167ac29c58d77d7cef4be7";
        private const string BgeFallbackUrl = "https://hf-mirror.com/CompendiumLabs/bge-base-zh-v1.5-gguf/resolve/main/bge-base-zh-v1.5-q8_0.gguf";

        private const string QwenFileName = "Qwen3-Embedding-0.6B-Q8_0.gguf";
        private const string QwenSha256 = "06507c7b42688469c4e7298b0a1e16deff06caf291cf0a5b278c308249c3e439";
        private const string QwenModelScopeUrl = "https://modelscope.cn/models/Qwen/Qwen3-Embedding-0.6B-GGUF/resolve/master/Qwen3-Embedding-0.6B-Q8_0.gguf";

        private const string LlamaVersion = "b10938";
        private const string LlamaZipUrl = "https://github.com/ggml-org/llama.cpp/releases/download/b10938/llama-b10938-bin-win-cpu-x64.zip";
        private const string LlamaZipSha256 = "BA39502946F4C0E966E5E93393618953DC4C005A252FBAF8C9786C33A9F8B60D";
        private const int DefaultServicePort = 12180;
        private static int _activePort = DefaultServicePort;

        private static readonly object _prepareLock = new object();
        private static Process _ownedServer;
        private static string _runningModelName;

        private const int PF_AVX2_INSTRUCTIONS_AVAILABLE = 40;

        [DllImport("kernel32.dll")]
        private static extern bool IsProcessorFeaturePresent(int processorFeature);

        public static bool IsCpuAvx2Supported()
        {
            try { return IsProcessorFeaturePresent(PF_AVX2_INSTRUCTIONS_AVAILABLE); }
            catch { return true; }
        }

        private static string ActiveServiceBaseUrl() { return "http://127.0.0.1:" + _activePort; }
        public static string BaseUrl(AppSettings settings) { return ActiveServiceBaseUrl(); }

        public static bool IsQwenSelected(AppSettings settings)
        {
            string m = settings == null ? "" : (settings.EmbeddingModel ?? "").Trim();
            return m.IndexOf("qwen", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>
        /// 升级平滑衔接：旧版默认配置写着 Qwen3-Embedding-0.6B，但本机从未下载过 Qwen3 文件、
        /// 且安装包已内置 BGE-Base-zh-v1.5 时，自动切到内置 BGE，做到升级后零下载开箱即用。
        /// 若用户已下载 Qwen3，则继续保留 Qwen3。
        /// </summary>
        public static bool AdoptBundledIfLegacyQwenMissing(AppSettings settings)
        {
            if (settings == null || !settings.UseLocalEmbedding) return false;
            if (!IsQwenSelected(settings)) return false;
            if (File.Exists(UserModelPath(QwenFileName))) return false;
            if (!IsBundledBgeAvailable()) return false;
            settings.EmbeddingModel = DefaultBundledModelName;
            settings.EmbeddingDimension = DefaultBundledDimension;
            return true;
        }

        public static string EffectiveModelName(AppSettings settings)
        {
            return IsQwenSelected(settings) ? QwenModelName : DefaultBundledModelName;
        }

        public static int ExpectedDimension(AppSettings settings)
        {
            return IsQwenSelected(settings) ? QwenDimension : DefaultBundledDimension;
        }

        public static bool IsPrepared(AppSettings settings)
        {
            string target = EffectiveModelName(settings);
            if (!string.IsNullOrEmpty(_runningModelName) &&
                !string.Equals(_runningModelName, target, StringComparison.OrdinalIgnoreCase))
                return false;
            return !string.IsNullOrEmpty(FindExistingModelPath(settings)) && ServiceReady();
        }

        /// <summary>检查当前所选本机模型文件是否已存在（内置或已下载），不发网络探测。</summary>
        public static bool ModelDownloaded()
        {
            return ModelDownloaded(null);
        }

        public static bool ModelDownloaded(AppSettings settings)
        {
            try { return !string.IsNullOrEmpty(FindExistingModelPath(settings)); }
            catch { return false; }
        }

        public static bool IsBundledBgeAvailable()
        {
            try { return !string.IsNullOrEmpty(FindBundledBgePath()); }
            catch { return false; }
        }

        public static bool IsSetupReadyForPrompt()
        {
            return IsPrepared(null);
        }

        public static void Prepare(AppSettings settings, LocalEmbeddingProgressHandler report, CancellationToken cancel)
        {
            lock (_prepareLock)
            {
                if (IsPrepared(settings))
                {
                    Report(report, "model-ready", EffectiveModelName(settings) + " 已就绪。", 100, true);
                    return;
                }
                PrepareCore(settings, report, cancel);
            }
        }

        private static void PrepareCore(AppSettings settings, LocalEmbeddingProgressHandler report, CancellationToken cancel)
        {
            ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072;
            bool useQwen = IsQwenSelected(settings);
            string displayName = useQwen ? QwenModelName : DefaultBundledModelName;
            string expectedHash = useQwen ? QwenSha256 : BgeSha256;
            string fileName = useQwen ? QwenFileName : BgeFileName;

            Report(report, "checking", "正在检查本机向量模型（" + displayName + "）…", -1, true);

            string modelPath = ResolveOrDownloadModel(useQwen, displayName, fileName, expectedHash, report, cancel);

            string runtimeDir = RuntimeDirectory();
            string serverExe = FindServerExe(runtimeDir);
            if (serverExe == null)
            {
                string archive = BundledRuntimeArchivePath();
                bool downloadedArchive = false;
                if (string.IsNullOrEmpty(archive) || !File.Exists(archive))
                {
                    archive = DownloadFile(LlamaZipUrl, "llama-" + LlamaVersion + ".zip", 10L * 1024L * 1024L,
                        "runtime-download", "正在准备向量推理组件：", report, cancel);
                    downloadedArchive = true;
                }
                try
                {
                    if (!VerifyFileHash(archive, LlamaZipSha256))
                        throw new InvalidOperationException("向量推理组件校验失败，请重新安装或重试。");
                    Report(report, "runtime-install", "正在解压向量推理组件…", -1, false);
                    ExtractArchive(archive, runtimeDir, cancel);
                }
                finally { if (downloadedArchive) try { File.Delete(archive); } catch { } }
                serverExe = FindServerExe(runtimeDir);
                if (serverExe == null) throw new InvalidOperationException("向量推理组件准备失败，请重试。");
            }

            // 如果之前运行的是另一个本机模型，先停掉再切新模型
            if (!string.IsNullOrEmpty(_runningModelName) &&
                !string.Equals(_runningModelName, displayName, StringComparison.OrdinalIgnoreCase))
            {
                StopOwnedServer();
            }

            if (!ServiceReady()) StartServer(serverExe, modelPath, useQwen, displayName, report, cancel);
            if (!ServiceReady()) throw new InvalidOperationException(displayName + " 初始化失败，请重试；如果问题持续，请联系支持人员。");
            if (settings != null) settings.LocalEmbeddingBaseUrl = ActiveServiceBaseUrl() + "/v1";
            _runningModelName = displayName;
            Report(report, "model-ready", displayName + " 已就绪，准备开始索引。", 100, true);
        }

        private static string ResolveOrDownloadModel(bool useQwen, string displayName, string fileName, string expectedHash,
            LocalEmbeddingProgressHandler report, CancellationToken cancel)
        {
            // 1. 若选择内置 BGE，优先直接复用随安装包附带的权重（零下载、零拷贝等待）
            if (!useQwen)
            {
                string bundled = FindBundledBgePath();
                if (!string.IsNullOrEmpty(bundled) && VerifyFileHash(bundled, expectedHash))
                {
                    Report(report, "model-ready", "已检测到内置向量模型（" + displayName + "），无需下载。", 40, true);
                    return bundled;
                }
            }

            // 2. 检查用户目录缓存
            string userModel = UserModelPath(fileName);
            if (File.Exists(userModel) && VerifyFileHash(userModel, expectedHash))
                return userModel;

            // 3. 需要下载（如用户选了高精度 Qwen3，或开发目录未带内置 BGE）
            if (File.Exists(userModel)) try { File.Delete(userModel); } catch { }
            string modelDir = Path.GetDirectoryName(userModel);
            Directory.CreateDirectory(modelDir);

            string url = useQwen ? QwenModelScopeUrl : BgeFallbackUrl;
            long minSize = useQwen ? 300L * 1024L * 1024L : 80L * 1024L * 1024L;
            string downloaded = DownloadFile(url, fileName, minSize,
                "model-download", "正在下载 " + displayName + "：", report, cancel);
            try
            {
                Report(report, "model-verify", "正在校验模型文件…", -1, false);
                if (!VerifyFileHash(downloaded, expectedHash))
                    throw new InvalidOperationException("下载的 " + displayName + " 模型校验失败（SHA-256 不匹配），已拒绝加载。");
                if (File.Exists(userModel)) File.Delete(userModel);
                File.Move(downloaded, userModel);
                downloaded = null;
                return userModel;
            }
            finally { if (downloaded != null) try { File.Delete(downloaded); } catch { } }
        }

        private static string FindExistingModelPath(AppSettings settings)
        {
            bool useQwen = IsQwenSelected(settings);
            if (!useQwen)
            {
                string bundled = FindBundledBgePath();
                if (!string.IsNullOrEmpty(bundled)) return bundled;
                string cached = UserModelPath(BgeFileName);
                return File.Exists(cached) ? cached : null;
            }
            string qwenPath = UserModelPath(QwenFileName);
            return File.Exists(qwenPath) ? qwenPath : null;
        }

        private static string FindBundledBgePath()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates = new string[]
            {
                Path.Combine(baseDir, BgeFileName),
                Path.Combine(Path.Combine(baseDir, "models"), BgeFileName),
                Path.GetFullPath(Path.Combine(baseDir, "..\\..\\assets\\dependencies\\" + BgeFileName))
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                try { if (File.Exists(candidates[i])) return candidates[i]; }
                catch { }
            }
            return null;
        }

        private static string DownloadFile(string url, string fileName, long minimumSize, string stage, string label,
            LocalEmbeddingProgressHandler report, CancellationToken cancel)
        {
            string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "downloads");
            Directory.CreateDirectory(root);
            string target = Path.Combine(root, fileName);
            string partial = target + ".download";
            try { if (File.Exists(partial)) File.Delete(partial); } catch { }
            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
            req.Method = "GET";
            req.UserAgent = "NoteRAG-LocalEmbeddingSetup/1.0";
            req.Timeout = 30000;
            req.ReadWriteTimeout = 30000;
            long total = -1, done = 0;
            try
            {
                using (CancellationTokenRegistration registration = cancel.Register(delegate { try { req.Abort(); } catch { } }))
                using (HttpWebResponse response = (HttpWebResponse)req.GetResponse())
                using (Stream input = response.GetResponseStream())
                using (FileStream output = new FileStream(partial, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    total = response.ContentLength;
                    byte[] buffer = new byte[1024 * 1024];
                    int read;
                    while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        cancel.ThrowIfCancellationRequested();
                        output.Write(buffer, 0, read);
                        done += read;
                        double percent = total > 0 ? (double)done * 100.0 / total : -1;
                        Report(report, stage, label + FormatBytes(done) + (total > 0 ? " / " + FormatBytes(total) : ""), percent, true);
                    }
                    output.Flush();
                }
                cancel.ThrowIfCancellationRequested();
                if (new FileInfo(partial).Length < minimumSize)
                    throw new InvalidOperationException("下载文件不完整，已停止安装：" + fileName);
                if (File.Exists(target)) File.Delete(target);
                File.Move(partial, target);
                return target;
            }
            catch
            {
                try { if (File.Exists(partial)) File.Delete(partial); } catch { }
                throw;
            }
        }

        private static void ExtractArchive(string archive, string destination, CancellationToken cancel)
        {
            Directory.CreateDirectory(destination);
            string root = Path.GetFullPath(destination).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            using (ZipArchive zip = ZipFile.OpenRead(archive))
            {
                foreach (ZipArchiveEntry entry in zip.Entries)
                {
                    cancel.ThrowIfCancellationRequested();
                    string path = Path.GetFullPath(Path.Combine(destination, entry.FullName.Replace('/', Path.DirectorySeparatorChar)));
                    if (!path.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("推理运行时压缩包包含非法路径，已停止解压。");
                    if (string.IsNullOrEmpty(entry.Name)) { Directory.CreateDirectory(path); continue; }
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    using (Stream input = entry.Open())
                    using (FileStream output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
                        input.CopyTo(output);
                }
            }
        }

        internal static string BuildServerArguments(string model, bool useQwen, string alias, int port, int cpuCount)
        {
            int procs = cpuCount > 0 ? cpuCount : Environment.ProcessorCount;
            int slots = useQwen ? Math.Max(1, Math.Min(2, procs / 2)) : Math.Max(2, Math.Min(4, procs / 2));
            int ctxSize = useQwen ? (slots * 2048) : (slots * 512);
            int batchSize = Math.Max(2048, ctxSize);
            int ubatchSize = Math.Min(2048, ctxSize);
            int threads = Math.Max(2, Math.Min(8, procs));
            string pooling = useQwen ? "last" : "cls";

            return "--model " + Quote(model) +
                   " --alias " + Quote(alias) +
                   " --embedding --pooling " + pooling +
                   " --host 127.0.0.1 --port " + port +
                   " --ctx-size " + ctxSize +
                   " --parallel " + slots +
                   " --batch-size " + batchSize +
                   " --ubatch-size " + ubatchSize +
                   " --cont-batching" +
                   " --threads " + threads +
                   " --threads-batch " + threads;
        }

        private static void StartServer(string serverExe, string model, bool useQwen, string alias,
            LocalEmbeddingProgressHandler report, CancellationToken cancel)
        {
            if (!IsCpuAvx2Supported())
                throw new InvalidOperationException("当前电脑处理器不支持 AVX2 指令集，无法运行内置离线向量引擎。请到「设置」切换为「自定义远端 Embedding 服务」或「本机 Ollama」。");

            Report(report, "runtime-start", "正在启动本机向量服务（" + alias + "）…", 75, false);
            if (AppSettings.IsLoopbackPortInUse(_activePort))
                _activePort = AppSettings.FindFreeLoopbackPort(DefaultServicePort, 100);

            string args = BuildServerArguments(model, useQwen, alias, _activePort, Environment.ProcessorCount);
            ProcessStartInfo psi = new ProcessStartInfo(serverExe, args);
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WindowStyle = ProcessWindowStyle.Hidden;
            psi.WorkingDirectory = Path.GetDirectoryName(serverExe);
            _ownedServer = Process.Start(psi);
            try
            {
                DateTime until = DateTime.UtcNow.AddSeconds(35);
                while (DateTime.UtcNow < until)
                {
                    cancel.ThrowIfCancellationRequested();
                    if (ServiceReady()) return;
                    if (_ownedServer == null || _ownedServer.HasExited)
                        throw new InvalidOperationException(alias + " 启动失败，请重试；如果问题持续，请联系支持人员。");
                    Thread.Sleep(500);
                }
                throw new InvalidOperationException("等待本机向量服务启动超时。");
            }
            catch
            {
                StopOwnedServer();
                throw;
            }
        }

        private static bool ServiceReady()
        {
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(ActiveServiceBaseUrl() + "/health");
                AppSettings.ApplyLoopbackNoProxy(req);
                req.Method = "GET";
                req.Timeout = 1500;
                using (HttpWebResponse response = (HttpWebResponse)req.GetResponse())
                    return response.StatusCode == HttpStatusCode.OK;
            }
            catch { return false; }
        }

        private static bool VerifyFileHash(string path, string expectedHash)
        {
            try
            {
                using (SHA256 sha = SHA256.Create())
                using (FileStream stream = File.OpenRead(path))
                {
                    byte[] hash = sha.ComputeHash(stream);
                    StringBuilder hex = new StringBuilder(hash.Length * 2);
                    for (int i = 0; i < hash.Length; i++) hex.Append(hash[i].ToString("x2"));
                    return string.Equals(hex.ToString(), expectedHash, StringComparison.OrdinalIgnoreCase);
                }
            }
            catch { return false; }
        }

        private static string RuntimeDirectory()
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "llama.cpp-" + LlamaVersion);
        }

        private static string BundledRuntimeArchivePath()
        {
            // 修复原代码 "llama-b" + LlamaVersion 拼出双 b（llama-bb10938）导致找不到随包运行时的缺陷
            string zipName = "llama-" + LlamaVersion + "-bin-win-cpu-x64.zip";
            string p1 = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, zipName);
            if (File.Exists(p1)) return p1;
            try
            {
                string p2 = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..\\..\\assets\\dependencies\\" + zipName));
                if (File.Exists(p2)) return p2;
            }
            catch { }
            return p1;
        }

        private static string UserModelPath(string fileName)
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "models", fileName);
        }

        private static string FindServerExe(string root)
        {
            if (!Directory.Exists(root)) return null;
            string[] files = Directory.GetFiles(root, "llama-server.exe", SearchOption.AllDirectories);
            return files.Length > 0 ? files[0] : null;
        }

        private static string Quote(string value) { return "\"" + (value ?? "").Replace("\"", "\\\"") + "\""; }

        private static string FormatBytes(long bytes)
        {
            if (bytes >= 1024L * 1024L * 1024L) return (bytes / 1024.0 / 1024.0 / 1024.0).ToString("0.0") + " GB";
            if (bytes >= 1024L * 1024L) return (bytes / 1024.0 / 1024.0).ToString("0") + " MB";
            return (bytes / 1024.0).ToString("0") + " KB";
        }

        private static void Report(LocalEmbeddingProgressHandler handler, string stage, string message, double percent, bool canCancel)
        {
            if (handler != null) handler(new LocalEmbeddingProgress { Stage = stage, Message = message, Percent = percent, CanCancel = canCancel });
        }

        public static void StopOwnedServer()
        {
            Process server = _ownedServer;
            _ownedServer = null;
            _runningModelName = null;
            if (server == null) return;
            try { if (!server.HasExited) server.Kill(); } catch { }
            try { server.Dispose(); } catch { }
        }
    }
}
