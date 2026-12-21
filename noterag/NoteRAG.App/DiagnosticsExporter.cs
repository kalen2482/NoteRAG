using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Json;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Win32;

namespace NoteRAG.App
{
    /// <summary>
    /// 开源版用一键脱敏诊断导出与一键复制报告生成器：
    /// 自动打码所有 API Key / Bearer Token / 密钥 / 密码，并剥离用户笔记原文 XML，仅保留排障所需的系统状态与日志。
    /// </summary>
    public static class DiagnosticsExporter
    {
        private const string TypeLibGuid = "{0EA692EE-BB50-4E3C-AEF0-356D91732725}";
        private const string ProgId = "NoteRAG.Connect";
        private const string WebView2ClientGuid = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}";

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
        private struct MEMORYSTATUSEX
        {
            public uint dwLength;
            public uint dwMemoryLoad;
            public ulong ullTotalPhys;
            public ulong ullAvailPhys;
            public ulong ullTotalPageFile;
            public ulong ullAvailPageFile;
            public ulong ullTotalVirtual;
            public ulong ullAvailVirtual;
            public ulong ullAvailExtendedVirtual;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GlobalMemoryStatusEx(ref MEMORYSTATUSEX lpBuffer);

        public static string SanitizeText(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string s = input;
            // 1. 剥离可能包含用户私密笔记正文的 XML 段落
            int xmlIdx = s.IndexOf("--- XML (", StringComparison.Ordinal);
            if (xmlIdx >= 0)
                s = s.Substring(0, xmlIdx) + "--- XML (<redacted for user privacy>) ---";
            s = Regex.Replace(s, @"<one:Page[\s\S]*?</one:Page>", "<one:Page redacted=\"true\" />", RegexOptions.IgnoreCase);
            // 2. 打码常见 Bearer / sk- 密钥
            s = Regex.Replace(s, @"(?i)(Bearer\s+)[A-Za-z0-9._\-]{6,}", "${1}***REDACTED***");
            s = Regex.Replace(s, @"\b(sk|pk|rk|ak)-[A-Za-z0-9_\-]{6,}", "${1}-***REDACTED***");
            // 3. 打码环境变量或日志里的敏感键值对
            s = Regex.Replace(s,
                @"(?i)\b(JWT_SECRET|SYSTEM_AES_KEY|OPENAI_API_KEY|ADMIN_PASSWORD|EMBEDDING_API_KEY)\s*=\s*([^\r\n\s]+)",
                "${1}=***REDACTED***");
            // 4. 打码 JSON 敏感字段
            s = Regex.Replace(s,
                @"(?i)(""(?:LlmApiKey|EmbeddingApiKey|JwtSecret|SystemAesKey|AdminPassword|api_key|apiKey|password|token)""\s*:\s*"")([^""]*)("")",
                delegate(Match m)
                {
                    return m.Groups[1].Value + (m.Groups[2].Value.Length > 0 ? "***REDACTED***" : "") + m.Groups[3].Value;
                });
            return s;
        }

        public static string BuildOneClickReport(AppSettings settings)
        {
            return BuildOneClickReport(settings, null, UpdateService.FallbackVersion, "开源版 · MIT No Anthropic");
        }

        public static string BuildOneClickReport(
            AppSettings settings,
            EngineManager engine,
            string appVersion,
            string editionLabel)
        {
            string ver = string.IsNullOrEmpty(appVersion) ? UpdateService.FallbackVersion : appVersion;
            string ed = string.IsNullOrEmpty(editionLabel) ? "开源版 · MIT No Anthropic" : editionLabel;

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("===== NoteRAG 一键诊断报告（已自动脱敏，不含 API Key 与笔记内容） =====");
            sb.AppendLine("GeneratedLocal: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            sb.AppendLine("GeneratedUtc: " + DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm:ss 'UTC'"));
            sb.AppendLine("NoteRAGVersion: v" + ver + " (" + ed + ")");

            string baseDir = "";
            string exePath = "";
            try { baseDir = AppDomain.CurrentDomain.BaseDirectory ?? ""; } catch { }
            try
            {
                Assembly entry = Assembly.GetEntryAssembly();
                if (entry != null) exePath = entry.Location ?? "";
            }
            catch { }
            string localApp = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");

            sb.AppendLine("BaseDir: " + baseDir);
            if (!string.IsNullOrEmpty(exePath)) sb.AppendLine("ExePath: " + exePath);
            sb.AppendLine("ProcessBitness: " + (Environment.Is64BitProcess ? "x64" : "x86"));
            sb.AppendLine("IsAdminToken: " + IsAdministratorToken());
            sb.AppendLine("BaseDirHasNonAscii: " + ContainsNonAscii(baseDir));
            sb.AppendLine("LocalAppDataHasNonAscii: " + ContainsNonAscii(localApp));

            AppendWindowsAndHardwareSection(sb);
            AppendRuntimeSection(sb);
            AppendOfficeAndOneNoteSection(sb, baseDir);
            AppendEngineAndEmbeddingSection(sb, settings, engine, baseDir, localApp);
            AppendConfigSummarySection(sb, settings);
            AppendLogTailsSection(sb, engine, localApp);

            sb.AppendLine("===== End of NoteRAG Diagnostics =====");
            return SanitizeText(sb.ToString());
        }

        private static void AppendWindowsAndHardwareSection(StringBuilder sb)
        {
            sb.AppendLine();
            sb.AppendLine("[Windows 系统与硬件]");
            try
            {
                string prod = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "ProductName");
                string dispVer = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "DisplayVersion");
                string relId = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "ReleaseId");
                string buildStr = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "CurrentBuildNumber");
                object ubrObj = ReadHklmValue(RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "UBR");
                string editionId = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "EditionID");

                int buildNum = 0;
                int.TryParse(buildStr, out buildNum);
                string normProd = prod;
                if (buildNum >= 22000 && !string.IsNullOrEmpty(normProd) && normProd.StartsWith("Windows 10", StringComparison.OrdinalIgnoreCase))
                    normProd = "Windows 11" + normProd.Substring("Windows 10".Length);

                sb.AppendLine("WindowsProduct: " + (string.IsNullOrEmpty(normProd) ? "(unknown)" : normProd) +
                    (normProd != prod && !string.IsNullOrEmpty(prod) ? " (raw: " + prod + ")" : ""));
                sb.AppendLine("WindowsVersion: DisplayVersion=" + (string.IsNullOrEmpty(dispVer) ? relId : dispVer) +
                    ", Build=" + buildStr + (ubrObj != null ? ("." + ubrObj) : "") +
                    ", EditionID=" + editionId);
            }
            catch (Exception ex) { sb.AppendLine("WindowsRegistryError: " + ex.Message); }

            sb.AppendLine("OSVersion: " + Environment.OSVersion + " (64BitOS=" + Environment.Is64BitOperatingSystem + ")");
            sb.AppendLine("ProcessorCount: " + Environment.ProcessorCount);
            try
            {
                string cpu = ReadHklmString(RegistryView.Registry64, @"HARDWARE\DESCRIPTION\System\CentralProcessor\0", "ProcessorNameString");
                if (!string.IsNullOrEmpty(cpu)) sb.AppendLine("CpuName: " + cpu.Trim());
            }
            catch { }
            sb.AppendLine("CpuAvx2Supported: " + LocalEmbeddingSetup.IsCpuAvx2Supported());

            try
            {
                MEMORYSTATUSEX mem = new MEMORYSTATUSEX();
                mem.dwLength = (uint)Marshal.SizeOf(typeof(MEMORYSTATUSEX));
                if (GlobalMemoryStatusEx(ref mem))
                {
                    sb.AppendLine("MemoryMB: Total=" + (mem.ullTotalPhys / (1024UL * 1024UL)) +
                        ", Avail=" + (mem.ullAvailPhys / (1024UL * 1024UL)) +
                        ", Load=" + mem.dwMemoryLoad + "%");
                }
            }
            catch { }

            try
            {
                Screen[] screens = Screen.AllScreens;
                sb.AppendLine("MonitorCount: " + screens.Length);
                for (int i = 0; i < screens.Length; i++)
                    sb.AppendLine("  Monitor[" + i + "]: Primary=" + screens[i].Primary + " Bounds=" + screens[i].Bounds + " WorkArea=" + screens[i].WorkingArea);
            }
            catch { }
        }

        private static void AppendRuntimeSection(StringBuilder sb)
        {
            sb.AppendLine();
            sb.AppendLine("[运行时组件]");
            sb.AppendLine("ClrVersion: " + Environment.Version);
            try
            {
                object ndpRelObj = ReadHklmValue(RegistryView.Registry64, @"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release");
                if (ndpRelObj != null)
                {
                    int rel = Convert.ToInt32(ndpRelObj);
                    sb.AppendLine("DotNet4Full: " + DescribeDotNetRelease(rel) + " (Release=" + rel + ")");
                }
                else
                {
                    sb.AppendLine("DotNet4Full: (missing Release key)");
                }
            }
            catch (Exception ex) { sb.AppendLine("DotNet4FullError: " + ex.Message); }

            sb.AppendLine("WebView2Runtime: " + DetectWebView2Version());

            try
            {
                string vcVer = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64", "Version");
                object vcInst = ReadHklmValue(RegistryView.Registry64, @"SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64", "Installed");
                sb.AppendLine("VcRedistX64: Installed=" + (vcInst ?? "(none)") + ", Version=" + (string.IsNullOrEmpty(vcVer) ? "(none)" : vcVer));
            }
            catch (Exception ex) { sb.AppendLine("VcRedistX64Error: " + ex.Message); }
        }

        private static void AppendOfficeAndOneNoteSection(StringBuilder sb, string baseDir)
        {
            sb.AppendLine();
            sb.AppendLine("[Office 与 OneNote 详情]");
            try
            {
                bool foundC2r = false;
                foreach (RegistryView view in new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (RegistryKey k = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
                    {
                        if (k == null) continue;
                        foundC2r = true;
                        string ver = Convert.ToString(k.GetValue("VersionToReport") ?? "");
                        string plat = Convert.ToString(k.GetValue("Platform") ?? "");
                        string relIds = Convert.ToString(k.GetValue("ProductReleaseIds") ?? "");
                        string chan = Convert.ToString(k.GetValue("UpdateChannel") ?? "");
                        string folder = Convert.ToString(k.GetValue("ClientFolder") ?? "");
                        sb.AppendLine("OfficeC2R(" + (view == RegistryView.Registry64 ? "64" : "32") + "): Version=" + ver +
                            ", Platform=" + plat + ", Products=" + relIds);
                        sb.AppendLine("OfficeC2RChannel: " + DescribeOfficeChannel(chan) +
                            (string.IsNullOrEmpty(folder) ? "" : (", ClientFolder=" + folder)));
                        break;
                    }
                }
                if (!foundC2r) sb.AppendLine("OfficeC2R: (not detected)");

                string msi16 = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot", "Path");
                if (string.IsNullOrEmpty(msi16)) msi16 = ReadHklmString(RegistryView.Registry32, @"SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot", "Path");
                string msi15 = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Microsoft\Office\15.0\Common\InstallRoot", "Path");
                if (string.IsNullOrEmpty(msi15)) msi15 = ReadHklmString(RegistryView.Registry32, @"SOFTWARE\Microsoft\Office\15.0\Common\InstallRoot", "Path");
                if (!string.IsNullOrEmpty(msi16)) sb.AppendLine("OfficeMsi16Root: " + msi16);
                if (!string.IsNullOrEmpty(msi15)) sb.AppendLine("OfficeMsi15Root: " + msi15);
            }
            catch (Exception ex) { sb.AppendLine("OfficeDetectError: " + ex.Message); }

            try
            {
                string oneNoteExe = OneNoteAddinHealth.FindDesktopOneNoteExe();
                sb.AppendLine("OneNoteExePath: " + (string.IsNullOrEmpty(oneNoteExe) ? "(not found)" : oneNoteExe));
                if (!string.IsNullOrEmpty(oneNoteExe) && File.Exists(oneNoteExe))
                {
                    FileVersionInfo fvi = FileVersionInfo.GetVersionInfo(oneNoteExe);
                    sb.AppendLine("OneNoteExeVersion: File=" + fvi.FileVersion + ", Product=" + fvi.ProductVersion + ", Arch=" + DetectPeArch(oneNoteExe));
                }
                Process[] procs = Process.GetProcessesByName("ONENOTE");
                sb.AppendLine("OneNoteRunningProcs: " + procs.Length);
                for (int i = 0; i < procs.Length; i++) { try { procs[i].Dispose(); } catch { } }
            }
            catch (Exception ex) { sb.AppendLine("OneNoteExeError: " + ex.Message); }

            try
            {
                object hklm64Lb = ReadHklmValue(RegistryView.Registry64, @"SOFTWARE\Microsoft\Office\OneNote\Addins\" + ProgId, "LoadBehavior");
                object hklm32Lb = ReadHklmValue(RegistryView.Registry32, @"SOFTWARE\Microsoft\Office\OneNote\Addins\" + ProgId, "LoadBehavior");
                object hkcuLb = null;
                try
                {
                    using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\OneNote\Addins\" + ProgId))
                    {
                        if (k != null) hkcuLb = k.GetValue("LoadBehavior");
                    }
                }
                catch { }
                int dis16 = CountHkcuValues(@"Software\Microsoft\Office\16.0\OneNote\Resiliency\DisabledItems");
                int crash16 = CountHkcuValues(@"Software\Microsoft\Office\16.0\OneNote\Resiliency\CrashingAddinList");
                int dis15 = CountHkcuValues(@"Software\Microsoft\Office\15.0\OneNote\Resiliency\DisabledItems");
                int crash15 = CountHkcuValues(@"Software\Microsoft\Office\15.0\OneNote\Resiliency\CrashingAddinList");
                sb.AppendLine("AddinLoadBehavior: HKLM64=" + (hklm64Lb ?? "(none)") + ", HKLM32=" + (hklm32Lb ?? "(none)") + ", HKCU=" + (hkcuLb ?? "(none)"));
                sb.AppendLine("ResiliencyCounts: 16.0(Dis=" + dis16 + ",Crash=" + crash16 + "), 15.0(Dis=" + dis15 + ",Crash=" + crash15 + ")");

                string connectDll = "";
                if (!string.IsNullOrEmpty(baseDir))
                {
                    try { connectDll = Path.GetFullPath(Path.Combine(baseDir, @"..\NoteRAG.Connect\NoteRAG.Connect.dll")); }
                    catch { }
                }
                if (!string.IsNullOrEmpty(connectDll) && File.Exists(connectDll))
                    sb.AppendLine("ConnectAddinDll: exists=True, Version=" + FileVersionInfo.GetVersionInfo(connectDll).FileVersion);
                else
                    sb.AppendLine("ConnectAddinDll: exists=False");
            }
            catch (Exception ex) { sb.AppendLine("AddinRegError: " + ex.Message); }

            try
            {
                string tl64 = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Classes\TypeLib\" + TypeLibGuid + @"\1.1\0\win64", "");
                string tl32on64 = ReadHklmString(RegistryView.Registry64, @"SOFTWARE\Classes\TypeLib\" + TypeLibGuid + @"\1.1\0\Win32", "");
                string tl32 = ReadHklmString(RegistryView.Registry32, @"SOFTWARE\Classes\TypeLib\" + TypeLibGuid + @"\1.1\0\Win32", "");
                sb.AppendLine("TypeLibReg: win64=" + (string.IsNullOrEmpty(tl64) ? "(none)" : tl64) +
                    " | Win32(64)=" + (string.IsNullOrEmpty(tl32on64) ? "(none)" : tl32on64) +
                    " | Win32(32)=" + (string.IsNullOrEmpty(tl32) ? "(none)" : tl32));

                AddinHealthReport health = OneNoteAddinHealth.Check();
                sb.AppendLine("AddinHealthCheck: Ok=" + health.Ok +
                    ", DesktopOneNoteFound=" + health.DesktopOneNoteFound +
                    ", AddinRegistered=" + health.AddinRegistered +
                    ", DisabledOrResiliency=" + health.DisabledByUserOrResiliency +
                    ", TypeLibWin64Ok=" + health.TypeLibWin64Ok +
                    ", TypeLibLoadHr=0x" + health.TypeLibLoadHr.ToString("X8") +
                    ", ComLiveOk=" + health.ComLiveOk);
                sb.AppendLine("AddinHealthSummary: " + health.Summary);
            }
            catch (Exception ex) { sb.AppendLine("AddinHealthError: " + ex.Message); }
        }

        private static void AppendEngineAndEmbeddingSection(
            StringBuilder sb,
            AppSettings s,
            EngineManager engine,
            string baseDir,
            string localApp)
        {
            sb.AppendLine();
            sb.AppendLine("[本地检索引擎与向量组件]");
            try
            {
                string engExe = s == null ? "" : (s.EngineExePath ?? "");
                if (string.IsNullOrEmpty(engExe) && s != null)
                {
                    PathResolver.TryFixEnginePath(s);
                    engExe = s.EngineExePath ?? "";
                }
                bool engExists = !string.IsNullOrEmpty(engExe) && File.Exists(engExe);
                long engSize = engExists ? new FileInfo(engExe).Length : 0;
                sb.AppendLine("EngineExePath: " + (string.IsNullOrEmpty(engExe) ? "(empty)" : engExe) +
                    " (exists=" + engExists + (engExists ? (", " + (engSize / (1024L * 1024L)) + " MB") : "") + ")");

                string engDir = engExists ? Path.GetDirectoryName(engExe) : "";
                if (!string.IsNullOrEmpty(engDir))
                {
                    sb.AppendLine("EngineConfigExists: " + File.Exists(Path.Combine(engDir, "config", "config.yaml")) +
                        ", MigrationsExists: " + Directory.Exists(Path.Combine(engDir, "migrations", "sqlite")) +
                        ", JiebaDictExists=" + (!string.IsNullOrEmpty(EngineManager.ResolveJiebaDictDir(engDir))));
                    string defaultDataDir = Path.Combine(engDir, "data");
                    sb.AppendLine("InstallEngineDataDir: " + defaultDataDir + " (writable=" + EngineManager.IsDirectoryWritable(defaultDataDir) + ")");
                }
                string fallbackDataDir = Path.Combine(localApp, "engine-data");
                sb.AppendLine("FallbackEngineDataDir: " + fallbackDataDir + " (writable=" + EngineManager.IsDirectoryWritable(fallbackDataDir) + ")");

                string engUrl = s == null ? AppSettings.DefaultEngineBaseUrl : (s.EngineBaseUrl ?? "");
                int engPort = AppSettings.DefaultEnginePort;
                try { engPort = new Uri(engUrl).Port; } catch { }
                sb.AppendLine("EngineBaseUrl: " + engUrl +
                    " (port=" + engPort +
                    ", portInUse=" + AppSettings.IsLoopbackPortInUse(engPort) +
                    ", isUp=" + (engine != null ? engine.IsAlreadyUp().ToString() : "n/a") + ")");

                if (engine != null)
                {
                    sb.AppendLine("EngineSessionState: StartedByPanel=" + engine.StartedByThisPanel +
                        ", UsedFallback=" + engine.UsedLocalAppDataFallback +
                        ", LastExitCode=" + (engine.LastExitCode.HasValue ? engine.LastExitCode.Value.ToString() : "(none)"));
                    if (!string.IsNullOrEmpty(engine.LastWorkDir))
                        sb.AppendLine("LastWorkDir: " + engine.LastWorkDir);
                    if (!string.IsNullOrEmpty(engine.LastJiebaDictDir))
                        sb.AppendLine("LastJiebaDictDir: " + engine.LastJiebaDictDir);
                    if (!string.IsNullOrEmpty(engine.LastDbPath))
                    {
                        bool dbExists = File.Exists(engine.LastDbPath);
                        string dbSizeStr = dbExists ? ((new FileInfo(engine.LastDbPath).Length / 1024L) + " KB") : "missing";
                        sb.AppendLine("LastDbPath: " + engine.LastDbPath + " (" + dbSizeStr + ")");
                    }
                    if (!string.IsNullOrEmpty(engine.LastStorageDir))
                        sb.AppendLine("LastStorageDir: " + engine.LastStorageDir + " (exists=" + Directory.Exists(engine.LastStorageDir) + ")");
                    if (!string.IsNullOrEmpty(engine.LastStartError))
                        sb.AppendLine("LastStartError: " + engine.LastStartError);
                }
            }
            catch (Exception ex) { sb.AppendLine("EngineDiagError: " + ex.Message); }

            try
            {
                string embUrl = s != null ? LocalEmbeddingSetup.BaseUrl(s) : "http://127.0.0.1:12180";
                int embPort = 12180;
                try { embPort = new Uri(embUrl).Port; } catch { }
                sb.AppendLine("LocalEmbedding: SelectedModel=" + (s == null ? "(unknown)" : LocalEmbeddingSetup.EffectiveModelName(s)) +
                    ", ModelDownloaded=" + LocalEmbeddingSetup.ModelDownloaded(s) +
                    ", BundledBgeAvailable=" + LocalEmbeddingSetup.IsBundledBgeAvailable() +
                    ", Url=" + embUrl + ", portInUse=" + AppSettings.IsLoopbackPortInUse(embPort));

                string[] llamaHits = Directory.Exists(localApp)
                    ? Directory.GetFiles(localApp, "llama-server.exe", SearchOption.AllDirectories)
                    : new string[0];
                sb.AppendLine("LlamaServerExe: " + (llamaHits.Length > 0 ? llamaHits[0] : "(not yet unpacked)"));

                string installRoot = GetInstallRootFromBase(baseDir);
                List<string> modelRoots = new List<string>();
                if (!string.IsNullOrEmpty(installRoot)) modelRoots.Add(Path.Combine(installRoot, "models"));
                modelRoots.Add(Path.Combine(localApp, "models"));
                for (int r = 0; r < modelRoots.Count; r++)
                {
                    string mr = modelRoots[r];
                    if (!Directory.Exists(mr)) continue;
                    string[] ggufs = Directory.GetFiles(mr, "*.gguf", SearchOption.TopDirectoryOnly);
                    for (int g = 0; g < ggufs.Length; g++)
                    {
                        FileInfo fi = new FileInfo(ggufs[g]);
                        sb.AppendLine("ModelFile: " + fi.Name + " (" + (fi.Length / (1024L * 1024L)) + " MB, in " + mr + ")");
                    }
                }
            }
            catch (Exception ex) { sb.AppendLine("EmbeddingDiagError: " + ex.Message); }
        }

        private static void AppendConfigSummarySection(StringBuilder sb, AppSettings s)
        {
            sb.AppendLine();
            sb.AppendLine("[脱敏配置摘要]");
            if (s != null)
            {
                string notesDir = s.OneNoteDataDir ?? "";
                bool notesExists = !string.IsNullOrEmpty(notesDir) && Directory.Exists(notesDir);
                int mdCount = 0;
                if (notesExists)
                {
                    try { mdCount = Directory.GetFiles(notesDir, "*.md", SearchOption.AllDirectories).Length; } catch { mdCount = -1; }
                }
                sb.AppendLine("OneNoteDataDir: " + (string.IsNullOrEmpty(notesDir) ? "(empty)" : notesDir) +
                    " (exists=" + notesExists +
                    ", writable=" + (notesExists ? EngineManager.IsDirectoryWritable(notesDir).ToString() : "n/a") +
                    ", mdCount=" + mdCount + ")");
                sb.AppendLine("LlmApiBase: " + (s.LlmApiBase ?? "") + ", ChatModel=" + (s.ChatModel ?? "") +
                    ", HasLlmApiKey=" + (!string.IsNullOrWhiteSpace(s.LlmApiKey)));
                sb.AppendLine("UseOllama: " + s.UseOllama + ", OllamaBaseUrl=" + (s.OllamaBaseUrl ?? ""));
                sb.AppendLine("UseLocalEmbedding: " + s.UseLocalEmbedding + ", EmbeddingModel=" + (s.EmbeddingModel ?? "") +
                    ", Dim=" + s.EmbeddingDimension);
                sb.AppendLine("UiTheme: " + (s.UiTheme ?? "system") +
                    ", DockToOneNote=" + s.DockToOneNote +
                    ", ReserveSpaceMax=" + s.ReserveSpaceWhenOneNoteMaximized +
                    ", FollowLifecycle=" + s.FollowOneNoteLifecycle +
                    ", AutoOpenOneNote=" + s.AutoOpenOneNote);
            }

            try
            {
                StateStore st = new StateStore();
                st.Load();
                sb.AppendLine("State: HasKnowledgeBaseId=" + (!string.IsNullOrWhiteSpace(st.KnowledgeBaseId)) +
                    ", FirstRun=" + st.FirstRun +
                    ", LocalSetupGuideSeen=" + st.LocalSetupGuideSeen);
            }
            catch { }
        }

        private static void AppendLogTailsSection(StringBuilder sb, EngineManager engine, string localApp)
        {
            sb.AppendLine();
            sb.AppendLine("[近期日志摘要（已脱敏）]");
            string engLog = ReadTailLines(EngineManager.EngineLogPath, 25);
            if (string.IsNullOrEmpty(engLog) && engine != null) engLog = engine.GetRecentEngineLog(25);
            if (!string.IsNullOrEmpty(engLog))
            {
                sb.AppendLine("--- engine.log (tail 25) ---");
                sb.AppendLine(engLog);
            }
            else
            {
                sb.AppendLine("--- engine.log: (empty) ---");
            }

            string tempDir = Path.GetTempPath();
            AppendNamedLogTail(sb, "crash.log", Path.Combine(localApp, "crash.log"), 10);
            AppendNamedLogTail(sb, "settings_save.log", Path.Combine(localApp, "settings_save.log"), 10);
            AppendNamedLogTail(sb, "NoteRAG-connect.log", Path.Combine(tempDir, "NoteRAG-connect.log"), 10);
            AppendNamedLogTail(sb, "NoteRAG-update-error.log", Path.Combine(tempDir, "NoteRAG-update-error.log"), 10);
        }

        private static void AppendNamedLogTail(StringBuilder sb, string label, string path, int lines)
        {
            string tail = ReadTailLines(path, lines);
            if (string.IsNullOrEmpty(tail)) return;
            sb.AppendLine("--- " + label + " (tail " + lines + ") ---");
            sb.AppendLine(tail);
        }

        private static string ReadTailLines(string path, int maxLines)
        {
            try
            {
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return "";
                string[] all = File.ReadAllLines(path, Encoding.UTF8);
                if (all.Length == 0) return "";
                int start = all.Length > maxLines ? all.Length - maxLines : 0;
                StringBuilder sb = new StringBuilder();
                for (int i = start; i < all.Length; i++)
                    sb.AppendLine(all[i]);
                return SanitizeText(sb.ToString().TrimEnd());
            }
            catch { return ""; }
        }

        private static bool IsAdministratorToken()
        {
            try
            {
                WindowsIdentity id = WindowsIdentity.GetCurrent();
                if (id == null) return false;
                WindowsPrincipal pr = new WindowsPrincipal(id);
                return pr.IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch { return false; }
        }

        private static bool ContainsNonAscii(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            for (int i = 0; i < s.Length; i++)
                if (s[i] > 127) return true;
            return false;
        }

        private static string GetInstallRootFromBase(string baseDir)
        {
            try
            {
                if (string.IsNullOrEmpty(baseDir)) return "";
                string trimmed = baseDir.TrimEnd('\\', '/');
                DirectoryInfo d1 = Directory.GetParent(trimmed);
                DirectoryInfo d2 = d1 != null ? Directory.GetParent(d1.FullName) : null;
                return d2 != null ? d2.FullName : "";
            }
            catch { return ""; }
        }

        private static string ReadHklmString(RegistryView view, string subkey, string name)
        {
            object v = ReadHklmValue(view, subkey, name);
            return v == null ? "" : Convert.ToString(v).Trim();
        }

        private static object ReadHklmValue(RegistryView view, string subkey, string name)
        {
            try
            {
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (RegistryKey k = baseKey.OpenSubKey(subkey))
                {
                    if (k != null) return k.GetValue(name);
                }
            }
            catch { }
            return null;
        }

        private static int CountHkcuValues(string subkey)
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(subkey))
                    return k == null ? 0 : k.ValueCount;
            }
            catch { return -1; }
        }

        private static string DescribeDotNetRelease(int release)
        {
            if (release >= 533320) return "4.8.1+";
            if (release >= 528040) return "4.8";
            if (release >= 461808) return "4.7.2";
            if (release >= 461308) return "4.7.1";
            if (release >= 460798) return "4.7";
            if (release >= 394802) return "4.6.2";
            return "<4.6.2";
        }

        private static string DetectWebView2Version()
        {
            string[] paths = new string[]
            {
                @"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid,
                @"SOFTWARE\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid
            };
            for (int i = 0; i < paths.Length; i++)
            {
                string pv = ReadHklmString(RegistryView.Registry64, paths[i], "pv");
                if (!string.IsNullOrEmpty(pv)) return pv + " (HKLM)";
                pv = ReadHklmString(RegistryView.Registry32, paths[i], "pv");
                if (!string.IsNullOrEmpty(pv)) return pv + " (HKLM32)";
            }
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\EdgeUpdate\Clients\" + WebView2ClientGuid))
                {
                    if (k != null)
                    {
                        string pv = Convert.ToString(k.GetValue("pv") ?? "").Trim();
                        if (!string.IsNullOrEmpty(pv)) return pv + " (HKCU)";
                    }
                }
            }
            catch { }
            return "(not detected in registry)";
        }

        private static string DescribeOfficeChannel(string url)
        {
            if (string.IsNullOrEmpty(url)) return "(unknown)";
            string u = url.ToLowerInvariant();
            if (u.Contains("492350f6-3a01-4f97-b9c0-c7c6ddf67d60")) return "Current (" + url + ")";
            if (u.Contains("64256afe-f5d9-4f86-8936-8840a6a4f5be")) return "CurrentPreview (" + url + ")";
            if (u.Contains("55336b82-a18d-4dd6-b5f6-9e5095c314a6")) return "MonthlyEnterprise (" + url + ")";
            if (u.Contains("7ffbc6bf-bc32-4f92-8982-f9dd17fd3114")) return "SemiAnnual (" + url + ")";
            if (u.Contains("b8f9b850-328d-4355-9145-c59439a0c4cf")) return "SemiAnnualPreview (" + url + ")";
            if (u.Contains("5440fd1f-7ecb-4221-8110-145efaa6372f")) return "BetaChannel (" + url + ")";
            return url;
        }

        private static string DetectPeArch(string exePath)
        {
            try
            {
                using (FileStream fs = new FileStream(exePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (BinaryReader br = new BinaryReader(fs))
                {
                    if (fs.Length < 0x40 || br.ReadUInt16() != 0x5A4D) return "unknown";
                    fs.Seek(0x3C, SeekOrigin.Begin);
                    int peOffset = br.ReadInt32();
                    if (peOffset < 0 || peOffset + 6 > fs.Length) return "unknown";
                    fs.Seek(peOffset, SeekOrigin.Begin);
                    if (br.ReadUInt32() != 0x00004550) return "unknown";
                    ushort machine = br.ReadUInt16();
                    if (machine == 0x8664) return "x64";
                    if (machine == 0x014C) return "x86";
                    if (machine == 0xAA64) return "ARM64";
                    return "0x" + machine.ToString("X4");
                }
            }
            catch { return "unknown"; }
        }

        public static string ExportZip(AppSettings settings, string outputZipPath)
        {
            if (string.IsNullOrWhiteSpace(outputZipPath))
                throw new ArgumentException("诊断包保存路径为空");

            string dir = Path.GetDirectoryName(outputZipPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            if (File.Exists(outputZipPath)) File.Delete(outputZipPath);

            using (FileStream fs = new FileStream(outputZipPath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create, false))
            {
                AddTextEntry(zip, "system-info.txt", BuildOneClickReport(settings, null, UpdateService.FallbackVersion, "开源版 · MIT No Anthropic"));
                AddTextEntry(zip, "settings-redacted.json", BuildRedactedSettingsJson(settings));

                string tempDir = Path.GetTempPath();
                string localApp = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG");

                TryAddSanitizedFile(zip, Path.Combine(tempDir, "NoteRAG-connect.log"), "logs/NoteRAG-connect.log", 65536);
                TryAddSanitizedFile(zip, Path.Combine(tempDir, "NoteRAG-nav.log"), "logs/NoteRAG-nav.log", 65536);
                TryAddSanitizedFile(zip, Path.Combine(tempDir, "NoteRAG-update-error.log"), "logs/NoteRAG-update-error.log", 8192);
                TryAddSanitizedFile(zip, Path.Combine(localApp, "crash.log"), "logs/crash.log", 65536);
                TryAddSanitizedFile(zip, EngineManager.EngineLogPath, "logs/engine.log", 65536);
                TryAddSanitizedFile(zip, Path.Combine(localApp, "settings_save.log"), "logs/settings_save.log", 32768);
                TryAddSanitizedFile(zip, Path.Combine(localApp, "kb_stats.log"), "logs/kb_stats.log", 32768);
            }
            return outputZipPath;
        }

        private static string BuildRedactedSettingsJson(AppSettings s)
        {
            if (s == null) return "{}";
            try
            {
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(AppSettings));
                using (MemoryStream ms = new MemoryStream())
                {
                    ser.WriteObject(ms, s);
                    string raw = Encoding.UTF8.GetString(ms.ToArray());
                    return SanitizeText(raw);
                }
            }
            catch { return "{}"; }
        }

        private static void TryAddSanitizedFile(ZipArchive zip, string sourcePath, string entryName, int maxTailChars)
        {
            try
            {
                if (!File.Exists(sourcePath)) return;
                string content = File.ReadAllText(sourcePath, Encoding.UTF8);
                if (content.Length > maxTailChars)
                    content = "...[truncated]...\r\n" + content.Substring(content.Length - maxTailChars);
                AddTextEntry(zip, entryName, SanitizeText(content));
            }
            catch { }
        }

        private static void AddTextEntry(ZipArchive zip, string entryName, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            {
                byte[] bytes = Encoding.UTF8.GetBytes(content ?? "");
                s.Write(bytes, 0, bytes.Length);
            }
        }
    }
}
