using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace NoteRAG.App
{
    // 用户可配置项（在设置页自填，写入本地配置，Key 不外传）
    public class AppSettings
    {
        public const int DefaultEnginePort = 18680;
        public const string DefaultEngineBaseUrl = "http://127.0.0.1:18680";
        public const int DefaultLocalEmbeddingPort = 12180;
        public const string DefaultLocalEmbeddingBaseUrl = "http://127.0.0.1:12180/v1";

        /// <summary>本机回环请求强制绕过系统/Clash/企业代理，避免 127.0.0.1 被劫持导致 502 或超时。</summary>
        public static void ApplyLoopbackNoProxy(HttpWebRequest req)
        {
            if (req == null || req.RequestUri == null) return;
            try
            {
                if (req.RequestUri.IsLoopback) req.Proxy = null;
            }
            catch { }
        }

        /// <summary>检测本机 TCP 端口是否已被其他程序占用。</summary>
        public static bool IsLoopbackPortInUse(int port)
        {
            TcpListener probe = null;
            try
            {
                probe = new TcpListener(IPAddress.Loopback, port);
                probe.Start();
                return false;
            }
            catch { return true; }
            finally
            {
                if (probe != null) try { probe.Stop(); } catch { }
            }
        }

        /// <summary>从 preferredPort 起寻找第一个未被占用的本机空闲端口。</summary>
        public static int FindFreeLoopbackPort(int preferredPort, int maxScan)
        {
            int limit = maxScan < 1 ? 1 : maxScan;
            for (int offset = 0; offset < limit; offset++)
            {
                int candidate = preferredPort + offset;
                if (candidate > 65500) break;
                if (!IsLoopbackPortInUse(candidate)) return candidate;
            }
            return preferredPort;
        }

        public string EngineBaseUrl { get; set; }      // 内嵌引擎 REST 地址，默认 http://127.0.0.1:18680
        public string EngineExePath { get; set; }      // 引擎程序（NoteRAG-Engine.exe）绝对路径
        public string LlmApiBase { get; set; }         // 云端模型服务 Base URL
        public string LlmApiKey { get; set; }          // 云端 API Key（本地配置）
        public string ChatModel { get; set; }          // 对话模型名
        public string EmbeddingModel { get; set; }     // Embedding（检索用向量）模型名
        public string EmbeddingApiBase { get; set; }   // 嵌入服务 Base URL（可与对话服务不同）
        public string EmbeddingApiKey { get; set; }    // 嵌入服务 API Key（本地配置）
        public bool UseLocalEmbedding { get; set; }    // 使用本机 llama.cpp 运行 Qwen3 嵌入模型
        public string LocalEmbeddingBaseUrl { get; set; } // NoteRAG 管理的本机 Qwen3 OpenAI 兼容接口
        public int EmbeddingDimension { get; set; }    // 嵌入向量维度，默认 1024
        public string OneNoteDataDir { get; set; }     // OneNote 导出的 Markdown 目录
        public string KnowledgeBaseName { get; set; }  // WeKnora 知识库名
        public bool UseOllama { get; set; }            // 改用本机 Ollama（忽略云端模型）
        public string OllamaBaseUrl { get; set; }      // 本机 Ollama 地址
        public string AdminUser { get; set; }          // 引擎账号
        public string AdminEmail { get; set; }         // 引擎账号邮箱（登录/注册以 email 为唯一键）
        public string AdminPassword { get; set; }
        public string JwtSecret { get; set; }          // 引擎 JWT 签名密钥（本机随机生成，32 字符）
        public string SystemAesKey { get; set; }       // 引擎系统 AES 密钥（本机随机生成，恰好 32 字符）
        public bool DockToOneNote { get; set; }        // 启动时默认以右侧贴边侧边栏形态吸附 OneNote
        public bool ReserveSpaceWhenOneNoteMaximized { get; set; } // OneNote 最大化时自动分屏预留侧边栏空间（防遮挡）
        public bool ReserveSpaceInitialized { get; set; }
        public bool AutoExpandWorkbench { get; set; }  // 兼容旧配置字段
        public bool UiModeInitialized { get; set; }    // 区分旧配置与用户显式关闭
        public bool AutoOpenOneNote { get; set; }      // 启动 NoteRAG 时若 OneNote 未运行则自动打开并贴边
        public bool AutoOpenOneNoteInitialized { get; set; }
        public bool FollowOneNoteLifecycle { get; set; } // 关闭 OneNote 时自动关闭 NoteRAG；关闭后 NoteRAG 可独立运行
        public bool FollowOneNoteLifecycleInitialized { get; set; }
        public bool AutoStartWithOneNote { get; set; }   // 打开 OneNote 时自动启动 NoteRAG
        public bool AutoStartWithOneNoteInitialized { get; set; }
        public bool CloseOneNoteOnExit { get; set; }     // 关闭 NoteRAG 时同时关闭 OneNote
        public bool BundledBgeMigrated { get; set; }   // 一次性将旧版默认 Qwen3 切换到安装包内置的 BGE-Base-zh-v1.5
        public bool EnableMarkdownHotkeys { get; set; } // 启用 OneNote 内 Markdown 快捷键（Ctrl+Shift+V/M/C、Alt+/）
        public bool EnableLiveMarkdown { get; set; }    // 启用 OneNote 内输入 Markdown 按回车自动转换
        public bool MarkdownSettingsInitialized { get; set; }

        public bool EnginePortMigrated { get; set; }   // 一次性将旧默认 8080 迁至 18680 避免端口冲突
        public string UiTheme { get; set; }            // 外观主题："system"（跟随系统）| "light" | "dark"

        public AppSettings()
        {
            EngineBaseUrl = DefaultEngineBaseUrl;
            EngineExePath = "";
            LlmApiBase = "https://api.deepseek.com/v1";
            LlmApiKey = "";
            ChatModel = "deepseek-flash";
            EmbeddingModel = "bge-base-zh-v1.5";
            EmbeddingApiBase = "";
            EmbeddingApiKey = "";
            UseLocalEmbedding = true;
            LocalEmbeddingBaseUrl = "http://127.0.0.1:12180/v1";
            EmbeddingDimension = 768;
            OneNoteDataDir = "";
            KnowledgeBaseName = "NoteRAG-OneNote";
            UseOllama = false;
            OllamaBaseUrl = "http://127.0.0.1:11434";
            AdminUser = "admin";
            AdminEmail = "admin@local.com";
            AdminPassword = "";
            JwtSecret = "";
            SystemAesKey = "";
            DockToOneNote = true;
            ReserveSpaceWhenOneNoteMaximized = true;
            ReserveSpaceInitialized = true;
            AutoExpandWorkbench = false;
            UiModeInitialized = true;
            AutoOpenOneNote = true;
            AutoOpenOneNoteInitialized = true;
            FollowOneNoteLifecycle = true;
            FollowOneNoteLifecycleInitialized = true;
            AutoStartWithOneNote = true;
            AutoStartWithOneNoteInitialized = true;
            CloseOneNoteOnExit = false;
            BundledBgeMigrated = true;
            EnableMarkdownHotkeys = true;
            EnableLiveMarkdown = true;
            MarkdownSettingsInitialized = true;
            EnginePortMigrated = true;
            UiTheme = "system";
        }

        // 补齐缺失字段 / 纠正非法值。
        // 关键：DataContractJsonSerializer 反序列化不会调用构造函数，旧配置缺失的新字段
        // 会是 null/false，必须在读取后统一 Normalize。
        public void Normalize()
        {
            if (EngineBaseUrl == null) EngineBaseUrl = DefaultEngineBaseUrl;
            if (!EnginePortMigrated)
            {
                EnginePortMigrated = true;
                if (string.Equals(EngineBaseUrl.Trim().TrimEnd('/'), "http://127.0.0.1:8080", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(EngineBaseUrl.Trim().TrimEnd('/'), "http://localhost:8080", StringComparison.OrdinalIgnoreCase))
                {
                    EngineBaseUrl = DefaultEngineBaseUrl;
                }
            }
            if (EngineExePath == null) EngineExePath = "";
            if (LlmApiBase == null) LlmApiBase = "https://api.deepseek.com/v1";
            if (LlmApiKey == null) LlmApiKey = "";
            if (ChatModel == null) ChatModel = "deepseek-flash";
            if (EmbeddingModel == null) EmbeddingModel = "bge-base-zh-v1.5";
            if (EmbeddingApiBase == null) EmbeddingApiBase = "";
            if (EmbeddingApiKey == null) EmbeddingApiKey = "";
            if (LocalEmbeddingBaseUrl == null) LocalEmbeddingBaseUrl = "http://127.0.0.1:12180/v1";
            // Migration for settings created before bundled BGE-Base-zh-v1.5 became the default:
            // preserve existing Qwen3 or custom remote embedding users; only migrate legacy BGE-M3/Ollama defaults.
            if (string.Equals(EmbeddingModel, "bge-m3", StringComparison.OrdinalIgnoreCase) &&
                (UseLocalEmbedding || string.IsNullOrWhiteSpace(EmbeddingApiBase)))
            {
                UseLocalEmbedding = true;
                EmbeddingModel = "bge-base-zh-v1.5";
                EmbeddingDimension = 768;
            }
            if (EmbeddingDimension <= 0)
                EmbeddingDimension = EmbeddingModel.IndexOf("bge-base", StringComparison.OrdinalIgnoreCase) >= 0 ? 768 : 1024;
            if (OneNoteDataDir == null) OneNoteDataDir = "";
            if (KnowledgeBaseName == null) KnowledgeBaseName = "NoteRAG-OneNote";
            if (OllamaBaseUrl == null) OllamaBaseUrl = "http://127.0.0.1:11434";
            if (AdminUser == null) AdminUser = "admin";
            if (AdminEmail == null) AdminEmail = "admin@local.com";
            if (AdminPassword == null) AdminPassword = "";
            if (JwtSecret == null) JwtSecret = "";
            if (SystemAesKey == null) SystemAesKey = "";
            if (UiTheme != "light" && UiTheme != "dark" && UiTheme != "system") UiTheme = "system";
            if (!UiModeInitialized)
            {
                DockToOneNote = true;
                UiModeInitialized = true;
            }
            if (!ReserveSpaceInitialized)
            {
                ReserveSpaceWhenOneNoteMaximized = true;
                ReserveSpaceInitialized = true;
            }
            if (!AutoOpenOneNoteInitialized)
            {
                AutoOpenOneNote = true;
                AutoOpenOneNoteInitialized = true;
            }
            if (!FollowOneNoteLifecycleInitialized)
            {
                FollowOneNoteLifecycle = true;
                FollowOneNoteLifecycleInitialized = true;
            }
            if (!AutoStartWithOneNoteInitialized)
            {
                AutoStartWithOneNote = FollowOneNoteLifecycle;
                AutoStartWithOneNoteInitialized = true;
            }
            if (!BundledBgeMigrated)
            {
                BundledBgeMigrated = true;
            }
            if (!MarkdownSettingsInitialized)
            {
                EnableMarkdownHotkeys = true;
                EnableLiveMarkdown = true;
                MarkdownSettingsInitialized = true;
            }

            // DeepSeek discontinued the legacy chat/reasoner model IDs in 2026.
            // Keep older NoteRAG settings usable by translating them to current API IDs.
            // A GPT model name is not valid on the DeepSeek endpoint, so replace it only
            // when the configured provider is DeepSeek; leave custom OpenAI-compatible
            // providers untouched.
            if (LlmApiBase.IndexOf("api.deepseek.com", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                string model = ChatModel.Trim();
                if (model.StartsWith("deepseek-chat", StringComparison.OrdinalIgnoreCase))
                    ChatModel = "deepseek-flash";
                else if (model.StartsWith("deepseek-reasoner", StringComparison.OrdinalIgnoreCase))
                    ChatModel = "deepseek-v4-pro";
                else if (model.StartsWith("gpt-", StringComparison.OrdinalIgnoreCase))
                    ChatModel = "deepseek-flash";
            }
        }

        // 确保引擎密钥就绪：JwtSecret / SystemAesKey 为空时各生成一个恰好 32 字符的随机串；
        // 非损坏回落时（allowGenerateAdminPassword=true）若 AdminPassword 为空，则首次生成 16 位随机强口令。
        // 返回「本次是否发生了新的生成」，供调用方决定是否需要立即落盘以免重启后变化。
        public bool EnsureSecrets()
        {
            return EnsureSecrets(true);
        }

        public bool EnsureSecrets(bool allowGenerateAdminPassword)
        {
            bool generated = false;
            if (string.IsNullOrEmpty(JwtSecret)) { JwtSecret = GenerateSecret(); generated = true; }
            if (string.IsNullOrEmpty(SystemAesKey)) { SystemAesKey = GenerateSecret(); generated = true; }
            if (allowGenerateAdminPassword && string.IsNullOrEmpty(AdminPassword))
            {
                AdminPassword = GenerateStrongPassword(16);
                generated = true;
            }
            return generated;
        }

        // 生成满足 WeKnora 强口令策略的随机密码（大小写字母 + 数字 + 特殊字符，16 位）
        public static string GenerateStrongPassword(int length)
        {
            int len = length < 12 ? 12 : length;
            const string upper = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            const string lower = "abcdefghijklmnopqrstuvwxyz";
            const string digits = "0123456789";
            const string special = "!@#$%^&*-_+=";
            const string all = upper + lower + digits + special;

            char[] buf = new char[len];
            byte[] rnd = new byte[len * 4];
            using (RNGCryptoServiceProvider rng = new RNGCryptoServiceProvider())
            {
                rng.GetBytes(rnd);
                buf[0] = upper[rnd[0] % upper.Length];
                buf[1] = lower[rnd[1] % lower.Length];
                buf[2] = digits[rnd[2] % digits.Length];
                buf[3] = special[rnd[3] % special.Length];
                for (int i = 4; i < len; i++)
                {
                    uint v = BitConverter.ToUInt32(rnd, i * 2);
                    buf[i] = all[(int)(v % (uint)all.Length)];
                }
                for (int i = len - 1; i > 0; i--)
                {
                    uint v = BitConverter.ToUInt32(rnd, i * 3);
                    int j = (int)(v % (uint)(i + 1));
                    char tmp = buf[i];
                    buf[i] = buf[j];
                    buf[j] = tmp;
                }
            }
            return new string(buf);
        }

        // 生成恰好 32 字符的随机密钥：取 24 字节密码学安全随机数再 Base64。
        // 24 字节能被 3 整除，Base64 结果为 24/3*4 = 32 个字符（无填充），
        // 满足引擎对 SYSTEM_AES_KEY 必须为 32 字节的长度要求。
        private static string GenerateSecret()
        {
            byte[] raw = new byte[24];
            using (RNGCryptoServiceProvider rng = new RNGCryptoServiceProvider())
            {
                rng.GetBytes(raw);
            }
            return Convert.ToBase64String(raw);
        }
    }

    public class SettingsStore
    {
        private string _path;

        public SettingsStore()
            : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"))
        {
        }

        /// <summary>可指定目录的构造函数：测试用（避免测试覆盖用户真实配置）。</summary>
        public SettingsStore(string dir)
        {
            // 与 StateStore 保持一致：建目录失败不得让构造函数抛出 —— 本方法在窗体
            // 显示之前调用，一旦抛出就是"双击无反应/启动即崩"。这里吞掉，后续
            // Load() 会回退默认值、Save() 会由调用方 try/catch 兜底。
            try { Directory.CreateDirectory(dir); } catch { }
            _path = Path.Combine(dir, "settings.json");
        }

        public const string LegacyDefaultAdminPassword = "Admin12345";

        public static bool IsLegacyDefaultPassword(string pwd)
        {
            return !string.IsNullOrEmpty(pwd) && string.Equals(pwd, LegacyDefaultAdminPassword, StringComparison.Ordinal);
        }

        // 最近一次 Load 是否因「文件存在但读取/解析失败」而回退
        public bool LastLoadFailed { get; set; }

        // 最近一次 Load 是否从 .bak 备份恢复（提示用户"配置曾损坏，已用备份"）
        public bool RestoredFromBackup { get; set; }

        // 最近一次 Load 是否检测到磁盘上仍有未加密的明文凭据
        public bool LoadedPlaintextSecrets { get; private set; }

        // 最近一次 Load 是否已自动将明文凭据升级重写为 DPAPI 密文
        public bool MigratedOnLoad { get; private set; }

        public string FilePath { get { return _path; } }

        private string BackupPath { get { return _path + ".bak"; } }

        public AppSettings Load()
        {
            AppSettings s = null;
            LastLoadFailed = false;
            RestoredFromBackup = false;
            LoadedPlaintextSecrets = false;
            MigratedOnLoad = false;
            bool hadPlaintext = false;
            bool existed = false;
            try
            {
                existed = File.Exists(_path);
                if (existed) s = ReadFile(_path, out hadPlaintext);
            }
            catch { s = null; }

            // ★ 0.5.33：主文件坏了先试备份，不要直接回落到默认值。
            if (existed && s == null && File.Exists(BackupPath))
            {
                try
                {
                    s = ReadFile(BackupPath, out hadPlaintext);
                    if (s != null) RestoredFromBackup = true;
                }
                catch { s = null; }
            }

            if (existed && s == null) LastLoadFailed = true;
            if (s == null) s = new AppSettings();
            s.Normalize();

            if (!LastLoadFailed && hadPlaintext)
            {
                try
                {
                    Save(s);
                    MigratedOnLoad = true;
                    LoadedPlaintextSecrets = false;
                }
                catch
                {
                    LoadedPlaintextSecrets = true;
                }
            }
            return s;
        }

        public bool TryRotateLegacyAdminPassword(AppSettings s, bool alreadyRotated,
            Func<string, string, bool> syncEnginePassword, out string notice)
        {
            notice = "";
            if (s == null || alreadyRotated || !IsLegacyDefaultPassword(s.AdminPassword))
                return false;

            string newPwd = AppSettings.GenerateStrongPassword(16);
            if (syncEnginePassword != null)
            {
                bool synced = false;
                try { synced = syncEnginePassword(LegacyDefaultAdminPassword, newPwd); }
                catch { synced = false; }
                if (!synced)
                {
                    notice = "旧版默认引擎口令已加密保存，请点击「环境自检/保存设置」确认或重置引擎口令";
                    return false;
                }
            }

            s.AdminPassword = newPwd;
            Save(s);
            notice = "✓ 已自动将旧版默认引擎口令升级为 16 位随机强口令并加密保存";
            return true;
        }

        private const string DpapiPrefix = "dpapi:";
        private static readonly byte[] DpapiEntropy = Encoding.UTF8.GetBytes("NoteRAG.Settings.DPAPI.v1");

        public static string ProtectSecret(string plain)
        {
            if (string.IsNullOrEmpty(plain)) return "";
            if (plain.StartsWith(DpapiPrefix, StringComparison.Ordinal)) return plain;
            byte[] data = Encoding.UTF8.GetBytes(plain);
            byte[] cipher = ProtectedData.Protect(data, DpapiEntropy, DataProtectionScope.CurrentUser);
            return DpapiPrefix + Convert.ToBase64String(cipher);
        }

        public static string UnprotectSecret(string stored, out bool failed)
        {
            failed = false;
            if (string.IsNullOrEmpty(stored)) return "";
            if (!stored.StartsWith(DpapiPrefix, StringComparison.Ordinal))
                return stored; // 兼容旧版明文配置，保证升级平滑
            try
            {
                byte[] cipher = Convert.FromBase64String(stored.Substring(DpapiPrefix.Length));
                byte[] plain = ProtectedData.Unprotect(cipher, DpapiEntropy, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plain);
            }
            catch
            {
                failed = true;
                return "";
            }
        }

        private static bool HasAnyPlaintextSecret(AppSettings s)
        {
            if (s == null) return false;
            return IsUnprotectedValue(s.LlmApiKey)
                || IsUnprotectedValue(s.EmbeddingApiKey)
                || IsUnprotectedValue(s.AdminPassword)
                || IsUnprotectedValue(s.JwtSecret)
                || IsUnprotectedValue(s.SystemAesKey);
        }

        private static bool IsUnprotectedValue(string val)
        {
            return !string.IsNullOrEmpty(val) && !val.StartsWith(DpapiPrefix, StringComparison.Ordinal);
        }

        private static void UnprotectAllSecrets(AppSettings s)
        {
            if (s == null) return;
            bool f;
            s.LlmApiKey = UnprotectSecret(s.LlmApiKey, out f);
            s.EmbeddingApiKey = UnprotectSecret(s.EmbeddingApiKey, out f);
            s.AdminPassword = UnprotectSecret(s.AdminPassword, out f);
            s.JwtSecret = UnprotectSecret(s.JwtSecret, out f);
            s.SystemAesKey = UnprotectSecret(s.SystemAesKey, out f);
        }

        private static AppSettings CloneWithProtectedSecrets(AppSettings src)
        {
            return new AppSettings
            {
                EngineBaseUrl = src.EngineBaseUrl,
                EngineExePath = src.EngineExePath,
                LlmApiBase = src.LlmApiBase,
                LlmApiKey = ProtectSecret(src.LlmApiKey),
                ChatModel = src.ChatModel,
                EmbeddingModel = src.EmbeddingModel,
                EmbeddingApiBase = src.EmbeddingApiBase,
                EmbeddingApiKey = ProtectSecret(src.EmbeddingApiKey),
                UseLocalEmbedding = src.UseLocalEmbedding,
                LocalEmbeddingBaseUrl = src.LocalEmbeddingBaseUrl,
                EmbeddingDimension = src.EmbeddingDimension,
                OneNoteDataDir = src.OneNoteDataDir,
                KnowledgeBaseName = src.KnowledgeBaseName,
                UseOllama = src.UseOllama,
                OllamaBaseUrl = src.OllamaBaseUrl,
                AdminUser = src.AdminUser,
                AdminEmail = src.AdminEmail,
                AdminPassword = ProtectSecret(src.AdminPassword),
                JwtSecret = ProtectSecret(src.JwtSecret),
                SystemAesKey = ProtectSecret(src.SystemAesKey),
                DockToOneNote = src.DockToOneNote,
                ReserveSpaceWhenOneNoteMaximized = src.ReserveSpaceWhenOneNoteMaximized,
                ReserveSpaceInitialized = src.ReserveSpaceInitialized,
                AutoExpandWorkbench = src.AutoExpandWorkbench,
                UiModeInitialized = src.UiModeInitialized,
                AutoOpenOneNote = src.AutoOpenOneNote,
                AutoOpenOneNoteInitialized = src.AutoOpenOneNoteInitialized,
                FollowOneNoteLifecycle = src.FollowOneNoteLifecycle,
                FollowOneNoteLifecycleInitialized = src.FollowOneNoteLifecycleInitialized,
                AutoStartWithOneNote = src.AutoStartWithOneNote,
                AutoStartWithOneNoteInitialized = src.AutoStartWithOneNoteInitialized,
                CloseOneNoteOnExit = src.CloseOneNoteOnExit,
                BundledBgeMigrated = src.BundledBgeMigrated,
                EnableMarkdownHotkeys = src.EnableMarkdownHotkeys,
                EnableLiveMarkdown = src.EnableLiveMarkdown,
                MarkdownSettingsInitialized = src.MarkdownSettingsInitialized,
                EnginePortMigrated = src.EnginePortMigrated,
                UiTheme = src.UiTheme
            };
        }

        private static AppSettings ReadFile(string path, out bool hadPlaintextSecrets)
        {
            byte[] raw = File.ReadAllBytes(path);
            int offset = (raw.Length >= 3 && raw[0] == 0xEF && raw[1] == 0xBB && raw[2] == 0xBF) ? 3 : 0;
            DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(AppSettings));
            AppSettings s;
            using (MemoryStream ms = new MemoryStream(raw, offset, raw.Length - offset))
            {
                s = (AppSettings)ser.ReadObject(ms);
            }
            hadPlaintextSecrets = HasAnyPlaintextSecret(s);
            UnprotectAllSecrets(s);
            return s;
        }

        public void Save(AppSettings s)
        {
            if (s == null) return;
            s.Normalize();
            AppSettings diskCopy = CloneWithProtectedSecrets(s);
            DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(AppSettings));

            // ★ 0.5.33：原子写。
            // 旧实现 `File.Create(_path)` 先把原文件截断再写：一旦断电/杀进程/磁盘满，
            // 留下的就是 0 字节或半截 JSON，下次启动读失败 → 回落默认口令 → 登录被锁死。
            // 现在写临时文件 → Flush 到磁盘 → 原子替换，并保留上一版为 .bak。
            string tmp = _path + ".tmp";
            try
            {
                using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    ser.WriteObject(fs, diskCopy);
                    fs.Flush(true);
                }

                if (File.Exists(_path))
                {
                    try
                    {
                        File.Replace(tmp, _path, BackupPath, true);
                    }
                    catch (Exception)
                    {
                        // 某些文件系统不支持 Replace（或 .bak 被占用）：退回"复制 + 删除"，
                        // 仍然保证目标文件不会处于"已截断但未写完"的中间态。
                        File.Copy(tmp, _path, true);
                        try { File.Delete(tmp); } catch { }
                    }
                }
                else
                {
                    File.Move(tmp, _path);
                }
            }
            catch
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                throw;
            }
        }

        internal static string SettingsSaveLogPathOverride;

        internal static void LogSettingsSave(string message)
        {
            if (string.IsNullOrEmpty(message)) return;
            try
            {
                string path = !string.IsNullOrEmpty(SettingsSaveLogPathOverride)
                    ? SettingsSaveLogPathOverride
                    : Path.Combine(
                        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"),
                        "settings_save.log");
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                File.AppendAllText(path,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + message + Environment.NewLine,
                    Encoding.UTF8);
            }
            catch { }
        }

        private static string GetWebStr(Dictionary<string, object> d, string key)
        {
            if (d == null || !d.ContainsKey(key) || d[key] == null) return "";
            return Convert.ToString(d[key]);
        }

        internal static bool TryApplyAndSaveWebSettings(
            Dictionary<string, object> msg,
            AppSettings s,
            SettingsStore store,
            string bgeModelName,
            string qwenModelName,
            Action onNonLegacyPasswordSaved,
            out string prevAdminPwd,
            out string newAdminPwd,
            out bool useOllama,
            out string apiKey,
            out string errorMessage)
        {
            prevAdminPwd = "";
            newAdminPwd = "";
            useOllama = false;
            apiKey = "";
            errorMessage = "";
            LogSettingsSave("SaveSettingsFromWeb start");
            try
            {
                if (msg == null || s == null || store == null)
                    throw new InvalidOperationException("设置存储未初始化");

                prevAdminPwd = s.AdminPassword ?? "";
                useOllama = msg.ContainsKey("useOllama") && Convert.ToBoolean(msg["useOllama"]);
                apiKey = GetWebStr(msg, "llmApiKey").Trim();

                s.EnableLiveMarkdown = !msg.ContainsKey("enableLiveMarkdown") || Convert.ToBoolean(msg["enableLiveMarkdown"]);
                s.EnableMarkdownHotkeys = !msg.ContainsKey("enableMarkdownHotkeys") || Convert.ToBoolean(msg["enableMarkdownHotkeys"]);
                s.AutoOpenOneNote = !msg.ContainsKey("autoOpenOneNote") || Convert.ToBoolean(msg["autoOpenOneNote"]);
                s.FollowOneNoteLifecycle = !msg.ContainsKey("followOneNoteLifecycle") || Convert.ToBoolean(msg["followOneNoteLifecycle"]);
                s.FollowOneNoteLifecycleInitialized = true;
                s.AutoStartWithOneNote = !msg.ContainsKey("autoStartWithOneNote") || Convert.ToBoolean(msg["autoStartWithOneNote"]);
                s.AutoStartWithOneNoteInitialized = true;
                s.CloseOneNoteOnExit = msg.ContainsKey("closeOneNoteOnExit") && Convert.ToBoolean(msg["closeOneNoteOnExit"]);
                s.DockToOneNote = !msg.ContainsKey("dockToOneNote") || Convert.ToBoolean(msg["dockToOneNote"]);
                s.UiModeInitialized = true;
                s.ReserveSpaceWhenOneNoteMaximized = !msg.ContainsKey("reserveSpaceWhenOneNoteMaximized") || Convert.ToBoolean(msg["reserveSpaceWhenOneNoteMaximized"]);
                s.ReserveSpaceInitialized = true;
                string uiTheme = GetWebStr(msg, "uiTheme");
                s.UiTheme = (uiTheme == "light" || uiTheme == "dark") ? uiTheme : "system";
                s.UseOllama = useOllama;
                s.LlmApiBase = GetWebStr(msg, "llmApiBase").Trim();
                s.LlmApiKey = apiKey;
                s.ChatModel = GetWebStr(msg, "chatModel").Trim();
                s.OllamaBaseUrl = GetWebStr(msg, "ollamaBaseUrl").Trim();

                string embMode = GetWebStr(msg, "embedMode");
                if (embMode == "remote")
                {
                    s.UseLocalEmbedding = false;
                    s.EmbeddingApiBase = GetWebStr(msg, "embeddingApiBase").Trim();
                    s.EmbeddingApiKey = GetWebStr(msg, "embeddingApiKey").Trim();
                    s.EmbeddingModel = GetWebStr(msg, "embeddingModel").Trim();
                    int dim;
                    s.EmbeddingDimension = int.TryParse(GetWebStr(msg, "embeddingDimension"), out dim) && dim > 0 ? dim : 1024;
                }
                else if (embMode == "qwen")
                {
                    s.UseLocalEmbedding = true;
                    s.EmbeddingModel = qwenModelName;
                    s.EmbeddingDimension = 1024;
                }
                else
                {
                    s.UseLocalEmbedding = true;
                    s.EmbeddingModel = bgeModelName;
                    s.EmbeddingDimension = 768;
                }

                string newDir = GetWebStr(msg, "oneNoteDataDir").Trim();
                if (!string.IsNullOrEmpty(newDir)) s.OneNoteDataDir = newDir;
                newAdminPwd = GetWebStr(msg, "adminPassword").Trim();
                if (!string.IsNullOrEmpty(newAdminPwd)) s.AdminPassword = newAdminPwd;
                s.Normalize();

                store.Save(s);
                LogSettingsSave("Store.Save OK path=" + (store.FilePath ?? ""));
                if (onNonLegacyPasswordSaved != null && !IsLegacyDefaultPassword(s.AdminPassword) && !string.IsNullOrEmpty(s.AdminPassword))
                    onNonLegacyPasswordSaved();
                return true;
            }
            catch (Exception ex)
            {
                LogSettingsSave("Store.Save ERROR: " + ex.Message);
                errorMessage = "保存失败：" + ex.Message;
                return false;
            }
        }
    }
}
