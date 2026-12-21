using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace NoteRAG.App
{
    // 负责拉起/守护内嵌引擎（NoteRAG-Engine.exe），并做健康检查
    public class EngineManager
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetShortPathName(string lpszLongPath, StringBuilder lpszShortPath, uint cchBuffer);
        private const int MaxBufferedOutputLines = 100;
        private const long MaxEngineLogBytes = 512L * 1024L;

        private AppSettings _settings;
        private Process _engineProc;
        private readonly object _outputLock = new object();
        private readonly List<string> _recentOutput = new List<string>();

        // 是否由本面板拉起的引擎（Q-02：仅本面板拉起的才在关闭时停止）
        public bool StartedByThisPanel;

        /// <summary>
        /// 启动失败的具体原因，供界面**原样**显示。成功或尚未失败时为空串。
        /// 有它之后，界面就不用把"进程秒退"和"轮询超时"混成同一句"启动超时"了。
        /// </summary>
        public string LastStartError;

        public int? LastExitCode;
        public string LastDataDir;
        public string LastDbPath;
        public string LastStorageDir;
        public string LastWorkDir;
        public string LastJiebaDictDir;
        public bool UsedLocalAppDataFallback;

        public static string EngineLogPath
        {
            get
            {
                return Path.Combine(
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"),
                    "engine.log");
            }
        }

        public EngineManager(AppSettings s)
        {
            _settings = s;
        }

        public bool IsAlreadyUp()
        {
            // 纯存活探测：GET /api/v1/auth/config 在引擎鉴权白名单内，无需 Token，
            // 返回 200 即代表引擎已就绪。不得在此处加入任何登录/注册逻辑，
            // 否则「引擎库为空（无任何账号）」时会被误判为未就绪，导致启动死锁。
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(_settings.EngineBaseUrl + "/api/v1/auth/config");
                AppSettings.ApplyLoopbackNoProxy(req);
                req.Method = "GET";
                req.Accept = "application/json";
                req.Timeout = 2000;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                {
                    return resp.StatusCode == HttpStatusCode.OK;
                }
            }
            catch
            {
                return false;
            }
        }

        // 启动引擎进程（若未在运行）
        public void Start()
        {
            if (IsAlreadyUp())
            {
                StartedByThisPanel = false;
                return;
            }

            string exe = _settings.EngineExePath;
            if (string.IsNullOrEmpty(exe) || !File.Exists(exe))
            {
                // 复用 PathResolver 尝试自动纠正（BUG-01 / Q-07）
                if (PathResolver.TryFixEnginePath(_settings)) exe = _settings.EngineExePath;
            }
            if (string.IsNullOrEmpty(exe) || !File.Exists(exe))
            {
                throw new Exception("未找到引擎程序：" + _settings.EngineExePath +
                    "，请到「设置」页 → 高级设置 指定正确的 NoteRAG-Engine.exe 路径");
            }

            string workDir = Path.GetDirectoryName(exe);
            string effectiveWorkDir = workDir;
            int desiredPort = ActualPort();
            // ★ 商业化端口防冲突：若目标端口已被其他软件占用，自动漂移至空闲高端口，
            // 并在用户可写目录生成隔离配置（绝不写 Program Files），保持 DB_PATH 指向原知识库。
            if (AppSettings.IsLoopbackPortInUse(desiredPort))
            {
                int freePort = AppSettings.FindFreeLoopbackPort(
                    desiredPort < 18680 ? AppSettings.DefaultEnginePort : (desiredPort + 1), 100);
                string runtimeDir = PrepareRuntimeWorkDirWithPort(workDir, freePort);
                if (!string.IsNullOrEmpty(runtimeDir))
                {
                    effectiveWorkDir = runtimeDir;
                    _settings.EngineBaseUrl = "http://127.0.0.1:" + freePort;
                    desiredPort = freePort;
                }
            }
            else if (desiredPort != AppSettings.DefaultEnginePort)
            {
                string runtimeDir = PrepareRuntimeWorkDirWithPort(workDir, desiredPort);
                if (!string.IsNullOrEmpty(runtimeDir))
                    effectiveWorkDir = runtimeDir;
            }

            LastWorkDir = effectiveWorkDir;
            LastExitCode = null;
            LastStartError = null;
            lock (_outputLock) { _recentOutput.Clear(); }

            ProcessStartInfo psi = new ProcessStartInfo(exe);
            psi.WorkingDirectory = effectiveWorkDir;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;

            InjectEnv(psi, workDir);
            ResetAndWriteLogHeader(effectiveWorkDir, desiredPort);

            Process proc = new Process();
            proc.StartInfo = psi;
            proc.OutputDataReceived += delegate(object sender, DataReceivedEventArgs e)
            {
                if (e != null && e.Data != null) RecordEngineOutput(false, e.Data);
            };
            proc.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e)
            {
                if (e != null && e.Data != null) RecordEngineOutput(true, e.Data);
            };

            proc.Start();
            proc.BeginOutputReadLine();
            proc.BeginErrorReadLine();
            _engineProc = proc;
            StartedByThisPanel = true;

            // ★ 秒退检测放在 WaitHealthy() 后台线程，避免阻塞 UI 线程。
            // 通过异步 stdout/stderr 采集，秒退时可直接呈现真实错误原因，方便用户排障或一键诊断。
        }

        // 注入模型服务配置（云端或本机 Ollama）
        private void InjectEnv(ProcessStartInfo psi, string workDir)
        {
            psi.EnvironmentVariables["GIN_MODE"] = "release";
            psi.EnvironmentVariables["DB_DRIVER"] = "sqlite";
            psi.EnvironmentVariables["DISABLE_REGISTRATION"] = "false";
            psi.EnvironmentVariables["AUTO_MIGRATE"] = "true";
            psi.EnvironmentVariables["SERVER_PORT"] = ActualPort().ToString();

            // ★ 0.5.34 关键修复：必须显式指定检索驱动 ★
            psi.EnvironmentVariables["RETRIEVE_DRIVER"] = "sqlite";

            // 本地文件存储：必须显式绑定至已探测可写的 LOCAL_STORAGE_BASE_DIR，
            // 防止安装目录（Program Files）ACL / 勒索软件防护阻止写 ./data/files 导致 Go panic(exit code 2)。
            psi.EnvironmentVariables["STORAGE_TYPE"] = "local";

            // NoteRAG's managed llama.cpp embedding server is intentionally bound to loopback.
            if (_settings.UseLocalEmbedding)
            {
                string ssrfWhitelist = psi.EnvironmentVariables["SSRF_WHITELIST"];
                psi.EnvironmentVariables["SSRF_WHITELIST"] = AddLocalEmbeddingHostToSsrfWhitelist(ssrfWhitelist);
            }

            // 显式探测数据目录写权限；若安装目录不可写，自动兜底到 %LOCALAPPDATA%\NoteRAG\engine-data\
            string dbPath;
            string storageDir;
            bool fellBack;
            string dataDir = ResolveWritableDataDir(workDir, null, out dbPath, out storageDir, out fellBack);
            LastDataDir = dataDir;
            LastDbPath = dbPath;
            LastStorageDir = storageDir;
            UsedLocalAppDataFallback = fellBack;
            if (!string.IsNullOrEmpty(dbPath))
                psi.EnvironmentVariables["DB_PATH"] = dbPath;
            if (!string.IsNullOrEmpty(storageDir))
                psi.EnvironmentVariables["LOCAL_STORAGE_BASE_DIR"] = storageDir;

            string jiebaDir = ResolveJiebaDictDir(workDir);
            LastJiebaDictDir = jiebaDir;
            if (!string.IsNullOrEmpty(jiebaDir))
                psi.EnvironmentVariables["JIEBA_DICT_DIR"] = jiebaDir;

            // 引擎（server 版）不会自读 .env.lite，密钥必须由启动方注入；
            // 仅当已生成（非空）时注入，避免空值带来风险。
            if (!string.IsNullOrEmpty(_settings.JwtSecret))
                psi.EnvironmentVariables["JWT_SECRET"] = _settings.JwtSecret;
            if (!string.IsNullOrEmpty(_settings.SystemAesKey))
                psi.EnvironmentVariables["SYSTEM_AES_KEY"] = _settings.SystemAesKey;
            if (_settings.UseOllama)
            {
                string oll = string.IsNullOrEmpty(_settings.OllamaBaseUrl) ? "http://127.0.0.1:11434" : _settings.OllamaBaseUrl;
                psi.EnvironmentVariables["USE_OLLAMA"] = "true";
                psi.EnvironmentVariables["OLLAMA_BASE_URL"] = oll;
                psi.EnvironmentVariables["OPENAI_BASE_URL"] = oll;
                psi.EnvironmentVariables["OPENAI_API_KEY"] = "ollama";
            }
            else
            {
                if (!string.IsNullOrEmpty(_settings.LlmApiKey))
                    psi.EnvironmentVariables["OPENAI_API_KEY"] = _settings.LlmApiKey;
                if (!string.IsNullOrEmpty(_settings.LlmApiBase))
                    psi.EnvironmentVariables["OPENAI_BASE_URL"] = _settings.LlmApiBase;
            }

            // ★ 防止系统全局代理（Clash/V2Ray/企业代理）劫持引擎到本机 llama-server 或 Ollama 的回环调用
            string existingNoProxy = psi.EnvironmentVariables["NO_PROXY"];
            string mergedNoProxy = AddLoopbackToNoProxy(existingNoProxy);
            psi.EnvironmentVariables["NO_PROXY"] = mergedNoProxy;
            psi.EnvironmentVariables["no_proxy"] = mergedNoProxy;
        }

        internal static string AddLoopbackToNoProxy(string current)
        {
            string res = current ?? "";
            string[] needed = new string[] { "127.0.0.1", "localhost" };
            for (int n = 0; n < needed.Length; n++)
            {
                string host = needed[n];
                bool found = false;
                if (!string.IsNullOrWhiteSpace(res))
                {
                    string[] parts = res.Split(',');
                    for (int i = 0; i < parts.Length; i++)
                    {
                        if (string.Equals(parts[i].Trim(), host, StringComparison.OrdinalIgnoreCase))
                        {
                            found = true;
                            break;
                        }
                    }
                }
                if (!found)
                    res = string.IsNullOrWhiteSpace(res) ? host : (res.Trim().TrimEnd(',') + "," + host);
            }
            return res;
        }

        private static string PrepareRuntimeWorkDirWithPort(string sourceWorkDir, int port)
        {
            try
            {
                string runtimeDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "NoteRAG", "engine-runtime");
                string srcConfig = Path.Combine(sourceWorkDir, "config");
                string dstConfig = Path.Combine(runtimeDir, "config");
                string srcMig = Path.Combine(sourceWorkDir, "migrations");
                string dstMig = Path.Combine(runtimeDir, "migrations");

                CopyDirectoryRecursive(srcConfig, dstConfig);
                CopyDirectoryRecursive(srcMig, dstMig);

                string yamlPath = Path.Combine(dstConfig, "config.yaml");
                if (File.Exists(yamlPath))
                {
                    string yaml = File.ReadAllText(yamlPath, Encoding.UTF8);
                    yaml = System.Text.RegularExpressions.Regex.Replace(
                        yaml, @"(?m)^(\s*port\s*:\s*)\d+", "${1}" + port);
                    yaml = System.Text.RegularExpressions.Regex.Replace(
                        yaml, @"(?m)^(\s*host\s*:\s*)""?0\.0\.0\.0""?", "${1}\"127.0.0.1\"");
                    File.WriteAllText(yamlPath, yaml, new UTF8Encoding(false));
                }
                return runtimeDir;
            }
            catch { return null; }
        }

        internal static bool IsDirectoryWritable(string dir)
        {
            if (string.IsNullOrEmpty(dir)) return false;
            try
            {
                Directory.CreateDirectory(dir);
                string probe = Path.Combine(dir, ".noterag_write_probe_" + Guid.NewGuid().ToString("N") + ".tmp");
                File.WriteAllText(probe, "ok", new UTF8Encoding(false));
                if (File.Exists(probe)) File.Delete(probe);
                return true;
            }
            catch
            {
                return false;
            }
        }

        internal static string ResolveWritableDataDir(
            string workDir,
            string localAppDataRoot,
            out string dbPath,
            out string storageDir,
            out bool fellBackToLocalAppData)
        {
            string appRoot = string.IsNullOrEmpty(localAppDataRoot)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG")
                : localAppDataRoot;
            string defaultDataDir = string.IsNullOrEmpty(workDir) ? "" : Path.Combine(workDir, "data");
            string defaultDb = string.IsNullOrEmpty(defaultDataDir) ? "" : Path.Combine(defaultDataDir, "noterag.db");
            string fallbackDataDir = Path.Combine(appRoot, "engine-data");
            string fallbackDb = Path.Combine(fallbackDataDir, "noterag.db");

            string chosenDir = null;
            dbPath = "";
            fellBackToLocalAppData = false;

            string legacy = string.IsNullOrEmpty(workDir) ? null : FindLegacyDatabase(workDir);
            if (!string.IsNullOrEmpty(legacy) && (string.IsNullOrEmpty(defaultDb) || !File.Exists(defaultDb)))
            {
                string legacyDir = Path.GetDirectoryName(legacy);
                if (IsDirectoryWritable(legacyDir))
                {
                    chosenDir = legacyDir;
                    dbPath = legacy;
                }
            }

            if (chosenDir == null && !string.IsNullOrEmpty(defaultDb) && File.Exists(defaultDb) && IsDirectoryWritable(defaultDataDir))
            {
                chosenDir = defaultDataDir;
                dbPath = defaultDb;
            }
            else if (chosenDir == null && File.Exists(fallbackDb) && IsDirectoryWritable(fallbackDataDir))
            {
                chosenDir = fallbackDataDir;
                dbPath = fallbackDb;
                fellBackToLocalAppData = true;
            }
            else if (chosenDir == null && !string.IsNullOrEmpty(defaultDataDir) && IsDirectoryWritable(defaultDataDir))
            {
                chosenDir = defaultDataDir;
                dbPath = defaultDb;
            }
            else if (chosenDir == null)
            {
                chosenDir = fallbackDataDir;
                dbPath = fallbackDb;
                fellBackToLocalAppData = true;
                try { Directory.CreateDirectory(fallbackDataDir); } catch { }
            }

            storageDir = Path.Combine(chosenDir, "files");
            try { Directory.CreateDirectory(storageDir); } catch { }
            return chosenDir;
        }

        private void ResetAndWriteLogHeader(string effectiveWorkDir, int port)
        {
            try
            {
                string logPath = EngineLogPath;
                string dir = Path.GetDirectoryName(logPath);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                if (File.Exists(logPath) && new FileInfo(logPath).Length > MaxEngineLogBytes)
                    File.WriteAllText(logPath, "", new UTF8Encoding(false));

                string header = "[" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "] [START] " +
                    "port=" + port +
                    " workDir=" + (effectiveWorkDir ?? "") +
                    " dataDir=" + (LastDataDir ?? "") +
                    " fallback=" + UsedLocalAppDataFallback +
                    " jiebaDict=" + (LastJiebaDictDir ?? "") + Environment.NewLine;
                File.AppendAllText(logPath, DiagnosticsExporter.SanitizeText(header), new UTF8Encoding(false));
            }
            catch { }
        }

        internal static bool HasAllJiebaDictFiles(string dir)
        {
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return false;
            string[] req = new string[]
            {
                "jieba.dict.utf8",
                "hmm_model.utf8",
                "user.dict.utf8",
                "idf.utf8",
                "stop_words.utf8"
            };
            for (int i = 0; i < req.Length; i++)
            {
                if (!File.Exists(Path.Combine(dir, req[i]))) return false;
            }
            return true;
        }

        internal static string ResolveJiebaDictDir(string workDir)
        {
            List<string> candidates = new List<string>();
            if (!string.IsNullOrEmpty(workDir))
            {
                candidates.Add(Path.Combine(workDir, "dict"));
                try
                {
                    DirectoryInfo parent = Directory.GetParent(workDir);
                    if (parent != null)
                    {
                        candidates.Add(Path.Combine(Path.Combine(parent.FullName, "engine"), "dict"));
                        candidates.Add(Path.Combine(Path.Combine(Path.Combine(parent.FullName, "assets"), "dependencies"), "jieba-dict"));
                        candidates.Add(Path.Combine(Path.Combine(parent.FullName, "weknora"), "dict"));
                    }
                }
                catch { }
            }
            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                if (!string.IsNullOrEmpty(baseDir))
                {
                    candidates.Add(Path.GetFullPath(Path.Combine(baseDir, @"..\..\engine\dict")));
                    candidates.Add(Path.GetFullPath(Path.Combine(baseDir, @"..\..\assets\dependencies\jieba-dict")));
                }
            }
            catch { }

            for (int i = 0; i < candidates.Count; i++)
            {
                string c = candidates[i];
                if (HasAllJiebaDictFiles(c))
                    return ToAsciiShortPathIfNeeded(c);
            }
            return "";
        }

        private static string ToAsciiShortPathIfNeeded(string dir)
        {
            if (string.IsNullOrEmpty(dir)) return "";
            bool hasNonAscii = false;
            for (int i = 0; i < dir.Length; i++)
            {
                if (dir[i] > 127) { hasNonAscii = true; break; }
            }
            if (!hasNonAscii) return dir;
            try
            {
                StringBuilder sb = new StringBuilder(512);
                uint n = GetShortPathName(dir, sb, (uint)sb.Capacity);
                if (n > 0 && n < sb.Capacity) return sb.ToString();
            }
            catch { }
            return dir;
        }

        private void RecordEngineOutput(bool isErr, string rawLine)
        {
            if (rawLine == null) return;
            string clean = DiagnosticsExporter.SanitizeText(rawLine);
            string prefixed = (isErr ? "[ERR] " : "[OUT] ") + clean;
            lock (_outputLock)
            {
                _recentOutput.Add(prefixed);
                while (_recentOutput.Count > MaxBufferedOutputLines)
                    _recentOutput.RemoveAt(0);
            }
            try
            {
                File.AppendAllText(
                    EngineLogPath,
                    "[" + DateTime.Now.ToString("HH:mm:ss") + "] " + prefixed + Environment.NewLine,
                    new UTF8Encoding(false));
            }
            catch { }
        }

        public string GetRecentEngineLog(int maxLines)
        {
            int limit = maxLines <= 0 ? 30 : maxLines;
            lock (_outputLock)
            {
                if (_recentOutput.Count == 0) return "";
                int start = _recentOutput.Count > limit ? _recentOutput.Count - limit : 0;
                StringBuilder sb = new StringBuilder();
                for (int i = start; i < _recentOutput.Count; i++)
                    sb.AppendLine(_recentOutput[i]);
                return sb.ToString().TrimEnd();
            }
        }

        internal static string ExtractConciseFailureReason(IList<string> lines)
        {
            if (lines == null || lines.Count == 0) return "";
            string[] priorityKeywords = new string[]
            {
                "panic:",
                "fatal",
                "failed to run application",
                "error reading config",
                "failed to create sqlite",
                "failed to",
                "bind:",
                "access is denied",
                "permission denied",
                "database is locked",
                "error"
            };

            string best = "";
            for (int k = 0; k < priorityKeywords.Length; k++)
            {
                string kw = priorityKeywords[k];
                for (int i = lines.Count - 1; i >= 0; i--)
                {
                    string raw = lines[i] ?? "";
                    string stripped = raw;
                    if (stripped.StartsWith("[ERR] ") || stripped.StartsWith("[OUT] "))
                        stripped = stripped.Substring(6);
                    stripped = stripped.Trim();
                    if (string.IsNullOrEmpty(stripped)) continue;
                    if (stripped.StartsWith("goroutine ", StringComparison.OrdinalIgnoreCase) ||
                        stripped.StartsWith("main.", StringComparison.OrdinalIgnoreCase) ||
                        stripped.StartsWith("github.com/", StringComparison.OrdinalIgnoreCase) ||
                        stripped.StartsWith("C:/", StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (stripped.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        best = stripped;
                        break;
                    }
                }
                if (!string.IsNullOrEmpty(best)) break;
            }

            if (string.IsNullOrEmpty(best))
            {
                for (int i = lines.Count - 1; i >= 0; i--)
                {
                    string stripped = (lines[i] ?? "").Trim();
                    if (stripped.StartsWith("[ERR] ") || stripped.StartsWith("[OUT] "))
                        stripped = stripped.Substring(6).Trim();
                    if (!string.IsNullOrEmpty(stripped) &&
                        !stripped.StartsWith("goroutine ", StringComparison.OrdinalIgnoreCase) &&
                        !stripped.StartsWith("C:/", StringComparison.OrdinalIgnoreCase))
                    {
                        best = stripped;
                        break;
                    }
                }
            }

            best = DiagnosticsExporter.SanitizeText(best);
            if (best.Length > 180) best = best.Substring(0, 177) + "...";
            return best;
        }

        private static void CopyDirectoryRecursive(string srcDir, string dstDir)
        {
            if (string.IsNullOrEmpty(srcDir) || !Directory.Exists(srcDir)) return;
            Directory.CreateDirectory(dstDir);
            string[] files = Directory.GetFiles(srcDir);
            for (int i = 0; i < files.Length; i++)
            {
                string target = Path.Combine(dstDir, Path.GetFileName(files[i]));
                File.Copy(files[i], target, true);
            }
            string[] dirs = Directory.GetDirectories(srcDir);
            for (int i = 0; i < dirs.Length; i++)
                CopyDirectoryRecursive(dirs[i], Path.Combine(dstDir, Path.GetFileName(dirs[i])));
        }

        internal static string AddLocalEmbeddingHostToSsrfWhitelist(string current)
        {
            if (!string.IsNullOrWhiteSpace(current))
            {
                string[] entries = current.Split(',');
                for (int i = 0; i < entries.Length; i++)
                    if (string.Equals(entries[i].Trim(), "127.0.0.1", StringComparison.OrdinalIgnoreCase))
                        return current;
            }
            return string.IsNullOrWhiteSpace(current) ? "127.0.0.1" : current.Trim().TrimEnd(',') + ",127.0.0.1";
        }

        /// <summary>
        /// 在旧布局位置找一个已存在的知识库文件，找不到返回 null。
        ///
        /// 旧布局（0.5.8 及更早）：{安装根}\weknora\data\weknora.db
        /// 新布局（0.5.9）        ：{安装根}\engine\data\noterag.db
        /// workDir 是引擎 exe 所在目录，两种情况都取它的上一级当"安装根"。
        /// 只为升级兜底，干净机首装永远走不到这里。
        /// </summary>
        private static string FindLegacyDatabase(string workDir)
        {
            try
            {
                DirectoryInfo parent = Directory.GetParent(workDir);
                if (parent == null) return null;
                string dir = Path.Combine(Path.Combine(parent.FullName, "weknora"), "data");

                // 旧名字优先，但两种情况都认 —— 万一上一次迁移只改了名没搬成功
                string a = Path.Combine(dir, "weknora.db");
                if (File.Exists(a)) return a;
                string b = Path.Combine(dir, "noterag.db");
                if (File.Exists(b)) return b;
            }
            catch { }
            return null;
        }

        // 等待引擎健康（登录成功即认为就绪），最多 maxSec 秒
        public bool WaitHealthy(int maxSec)
        {
            LastStartError = null;
            int waited = 0;
            while (waited < maxSec)
            {
                // 先看我们自己拉起的那个进程还在不在。
                // 引擎秒退（最常见原因是数据目录不可写）时，这里第 1 秒就能给出退出码，
                // 不必让用户面对"等了 60 秒然后说超时"这种没有任何信息量的结果。
                // 注意只认 _engineProc：引擎由别处（例如上次运行残留、别的程序）启动时
                // _engineProc 为 null，不能据此报失败。
                Process p = _engineProc;
                if (p != null)
                {
                    try
                    {
                        if (p.HasExited)
                        {
                            try { p.WaitForExit(500); } catch { }
                            LastExitCode = p.ExitCode;
                            string reason;
                            lock (_outputLock)
                            {
                                reason = ExtractConciseFailureReason(_recentOutput);
                            }
                            LastStartError = string.IsNullOrEmpty(reason)
                                ? ("引擎启动后立即退出（退出码 " + p.ExitCode + "），请到「设置」点击「一键诊断」复制信息给开发者定位。")
                                : ("引擎启动后立即退出（退出码 " + p.ExitCode + "）：" + reason + "（可到「设置」点击「一键诊断」复制信息）");
                            return false;
                        }
                    }
                    catch { }
                }

                if (IsAlreadyUp()) return true;
                Thread.Sleep(1000);
                waited++;
            }
            return IsAlreadyUp();
        }

        public void Stop()
        {
            Process proc = _engineProc;
            if (proc != null)
            {
                try
                {
                    if (!proc.HasExited)
                    {
                        proc.Kill();
                        // ★ 0.5.33：必须等它真的退出再返回。
                        // TerminateProcess 只是发信号，句柄/文件锁/SQLite WAL 的释放是异步的；
                        // 旧代码 Kill 后立刻置 null，紧接着重启会撞上"数据库被占用"，
                        // 而且进程对象不释放会留下句柄。
                        proc.WaitForExit(5000);
                    }
                }
                catch { }
                try { proc.Dispose(); } catch { }
            }
            _engineProc = null;
            StartedByThisPanel = false;
        }

        /// <summary>Restart the configured loopback engine so new local-model SSRF settings take effect.</summary>
        public void RestartForLocalEmbedding()
        {
            Uri engineUri;
            if (!Uri.TryCreate(_settings.EngineBaseUrl, UriKind.Absolute, out engineUri) || !engineUri.IsLoopback)
                throw new InvalidOperationException("当前引擎地址不是本机地址，未自动重启。请检查引擎配置后重试。");

            string fullConfiguredExe = "";
            try { if (!string.IsNullOrWhiteSpace(_settings.EngineExePath)) fullConfiguredExe = Path.GetFullPath(_settings.EngineExePath); } catch { }
            bool stopped = false;
            bool waitTimedOut = false;
            Process[] processes = Process.GetProcesses();
            for (int i = 0; i < processes.Length; i++)
            {
                Process process = processes[i];
                try
                {
                    if (process.HasExited) continue;
                    string processPath = "";
                    try { processPath = process.MainModule == null ? "" : process.MainModule.FileName; }
                    catch { continue; }
                    if (string.IsNullOrEmpty(fullConfiguredExe) ||
                        !string.Equals(Path.GetFullPath(processPath), fullConfiguredExe, StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (!process.HasExited)
                    {
                        process.Kill();
                        if (!process.WaitForExit(8000)) { waitTimedOut = true; break; }
                        stopped = true;
                    }
                }
                catch { }
                finally { try { process.Dispose(); } catch { } }
            }
            if (waitTimedOut)
                throw new InvalidOperationException("本机引擎未能及时停止，请稍后重试。");

            if (!stopped)
                throw new InvalidOperationException("检测到本机引擎正在运行，但无法确认其程序路径。请先在「知识库」页停止引擎，再重新执行本机模型设置。");
            DateTime deadline = DateTime.UtcNow.AddSeconds(10);
            while (DateTime.UtcNow < deadline && IsAlreadyUp()) Thread.Sleep(250);
            if (IsAlreadyUp())
                throw new InvalidOperationException("旧的本机引擎仍在运行，无法应用本机模型安全配置。请先停止引擎后重试。");
            Start();
        }

        // 引擎实际端口（端口被占用改用随机端口时，界面须显示真实端口）
        public int ActualPort()
        {
            try
            {
                Uri u = new Uri(_settings.EngineBaseUrl);
                return u.Port;
            }
            catch { return AppSettings.DefaultEnginePort; }
        }
    }
}
