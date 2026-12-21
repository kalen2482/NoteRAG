using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using AppContext = NoteRAG.App.Pages.AppContext;

namespace NoteRAG.App
{
    /// <summary>
    /// 基于系统内置 Microsoft Edge WebView2 的现代侧边栏界面控制器。
    /// 负责承载 NoteRAG.WebUi.sidebar.html，并与本机检索引擎、OneNote 实时页面感知、
    /// 一键写回笔记、多会话持久化记录及设置存储进行双向桥接。
    /// </summary>
    public sealed class WebSidebarController : IDisposable
    {
        private const string HtmlResourceName = "NoteRAG.WebUi.sidebar.html";

        private readonly MainForm _host;
        private readonly AppContext _ctx;
        private readonly ChatHistoryStore _historyStore;
        private readonly JavaScriptSerializer _json;

        private WebView2 _webView;
        private bool _ready;
        private bool _disposed;
        private readonly Queue<string> _pendingMessages = new Queue<string>();
        private string _pendingTab = null;
        private string _activeTab = "chat";
        private int _zeroStatsRetryCount = 0;
        private int _statsRefreshInFlight = 0;
        private int _statsRefreshPending = 0;
        private volatile bool _updateChecking;
        private volatile bool _updateDownloading;
        private bool _startupUpdateChecked;
        private string _notifiedUpdateVersion = "";
        private GitHubReleaseInfo _latestRelease;

        internal static void LogSettingsSave(string message)
        {
            SettingsStore.LogSettingsSave(message);
        }

        private ChatHistoryFileDto _historyData;
        private ChatHistorySessionDto _activeSession;

        private System.Windows.Forms.Timer _pageSenseTimer;
        private System.Windows.Forms.Timer _streamFlushTimer;
        private bool _pagePolling;
        private string _lastSensedPageId = null;
        private string _lastSensedPageTitle = null;
        private string _lastSensedSection = null;
        private bool _lastSensedOneNoteRunning = false;

        private CancellationTokenSource _chatCts;
        private CancellationTokenSource _indexCts;
        private volatile bool _streaming;
        private volatile bool _indexing;
        private string _pendingStreamText = "";
        private string _pendingThinkingStage = "";
        private bool _streamDirty;
        private DateTime _streamStartedUtc;
        private int _directInputChars;
        private int _lastElapsedHintSec;
        private readonly KbStateMachine _kbState = new KbStateMachine();

        public bool IsActive { get { return _webView != null; } }
        public bool IsIndexing { get { return _indexing; } }

        public WebSidebarController(MainForm host, AppContext ctx)
        {
            _host = host;
            _ctx = ctx;
            _historyStore = new ChatHistoryStore();
            _json = new JavaScriptSerializer();
            _json.MaxJsonLength = 32 * 1024 * 1024;

            _historyData = _historyStore.Load();
            EnsureActiveSession();
        }

        public bool TryAttach()
        {
            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                try { CoreWebView2Environment.SetLoaderDllFolderPath(baseDir); } catch { }

                string ver = CoreWebView2Environment.GetAvailableBrowserVersionString();
                if (string.IsNullOrEmpty(ver)) return false;

                _webView = new WebView2();
                _webView.Dock = DockStyle.Fill;
                _webView.DefaultBackgroundColor = System.Drawing.Color.FromArgb(246, 247, 251);
                _host.Controls.Add(_webView);
                _webView.BringToFront();

                InitializeWebViewAsync();
                return true;
            }
            catch
            {
                if (_webView != null)
                {
                    try { _host.Controls.Remove(_webView); _webView.Dispose(); } catch { }
                    _webView = null;
                }
                return false;
            }
        }

        private async void InitializeWebViewAsync()
        {
            try
            {
                string userDataFolder = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "NoteRAG", "webview2_cache");
                Directory.CreateDirectory(userDataFolder);

                CoreWebView2Environment env = await CoreWebView2Environment.CreateAsync(null, userDataFolder, null);
                if (_disposed || _webView == null) return;

                await _webView.EnsureCoreWebView2Async(env);
                if (_disposed || _webView == null || _webView.CoreWebView2 == null) return;

                CoreWebView2Settings ws = _webView.CoreWebView2.Settings;
                ws.AreDefaultContextMenusEnabled = false;
                ws.AreDevToolsEnabled = false;
                ws.IsStatusBarEnabled = false;
                ws.IsZoomControlEnabled = false;

                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                _webView.NavigateToString(LoadEmbeddedHtml());

                StartTimers();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("WebView2 init fallback: " + ex.Message);
                _host.FallbackToClassicUi();
            }
        }

        private static string LoadEmbeddedHtml()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream(HtmlResourceName))
            {
                if (s == null) return "<html><body>UI resource missing</body></html>";
                using (StreamReader sr = new StreamReader(s, Encoding.UTF8))
                    return sr.ReadToEnd();
            }
        }

        private void StartTimers()
        {
            _pageSenseTimer = new System.Windows.Forms.Timer();
            _pageSenseTimer.Interval = 1600;
            _pageSenseTimer.Tick += delegate { PollCurrentOneNotePage(); };
            _pageSenseTimer.Start();

            _streamFlushTimer = new System.Windows.Forms.Timer();
            _streamFlushTimer.Interval = 45;
            _streamFlushTimer.Tick += delegate { FlushStreamDelta(); };
        }

        private void PostToWeb(object payload)
        {
            if (_disposed || _webView == null) return;
            string json = _json.Serialize(payload);
            if (_host.InvokeRequired)
            {
                try { _host.BeginInvoke((Action)delegate { PostJsonOnUi(json); }); } catch { }
            }
            else
            {
                PostJsonOnUi(json);
            }
        }

        private void PostJsonOnUi(string json)
        {
            if (_disposed || _webView == null) return;
            if (!_ready || _webView.CoreWebView2 == null)
            {
                _pendingMessages.Enqueue(json);
                return;
            }
            try { _webView.CoreWebView2.PostWebMessageAsJson(json); } catch { }
        }

        private void OnWebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            string type = "";
            try
            {
                string raw = e.TryGetWebMessageAsString();
                if (string.IsNullOrEmpty(raw)) raw = e.WebMessageAsJson;
                Dictionary<string, object> msg = _json.Deserialize<Dictionary<string, object>>(raw);
                if (msg == null || !msg.ContainsKey("type")) return;

                type = Convert.ToString(msg["type"]);
                if (type == "ready")
                {
                    _ready = true;
                    while (_pendingMessages.Count > 0)
                    {
                        try { _webView.CoreWebView2.PostWebMessageAsJson(_pendingMessages.Dequeue()); } catch { }
                    }
                    PushFullInitialState();
                    ConsumeAndRunRibbonAiTask();
                    return;
                }
                if (type == "dragWindow") { _host.BeginDragWindow(); return; }
                if (type == "toggleDock") { _host.ToggleDockMode(); return; }
                if (type == "dockNow")
                {
                    _ctx.Settings.DockToOneNote = true;
                    _ctx.Settings.UiModeInitialized = true;
                    try { _ctx.Store.Save(_ctx.Settings); } catch { }
                    _host.ApplyDockSettingNow(true);
                    PushSettings();
                    return;
                }
                if (type == "toggleExpand") { _host.ToggleExpandMode(); return; }
                if (type == "winMin") { _host.WindowState = FormWindowState.Minimized; return; }
                if (type == "winClose") { _host.Close(); return; }
                if (type == "openOneNote") { _host.OpenOneNoteAndDock(); return; }
                if (type == "tabChanged")
                {
                    string tab = GetStr(msg, "tab");
                    if (!string.IsNullOrEmpty(tab)) _activeTab = tab;
                    if (tab == "kb") RefreshStatsAsync();
                    else if (tab == "settings") { PushSettings(); CheckAddinHealthAsync(false); }
                    return;
                }
                if (type == "copyText")
                {
                    string text = GetStr(msg, "text");
                    if (!string.IsNullOrEmpty(text))
                    {
                        try { Clipboard.SetText(text); PushToast("已复制到剪贴板"); }
                        catch (Exception ex) { PushToast("复制失败：" + ex.Message); }
                    }
                    return;
                }
                if (type == "insertToOneNote")
                {
                    string md = GetStr(msg, "markdown");
                    InsertMarkdownToOneNoteAsync(md);
                    return;
                }
                if (type == "openSource")
                {
                    if (msg.ContainsKey("source") && msg["source"] is Dictionary<string, object>)
                    {
                        Dictionary<string, object> sd = (Dictionary<string, object>)msg["source"];
                        SourceInfo si = new SourceInfo
                        {
                            PageId = GetStr(sd, "pageId"),
                            PageHint = GetStr(sd, "pageHint"),
                            RawTitle = GetStr(sd, "rawTitle"),
                            Notebook = GetStr(sd, "notebook"),
                            Section = GetStr(sd, "section"),
                            LocalPath = GetStr(sd, "filePath")
                        };
                        Thread nav = new Thread(delegate() { if (_ctx.Navigator != null) _ctx.Navigator.Navigate(si); });
                        nav.SetApartmentState(ApartmentState.STA);
                        nav.IsBackground = true;
                        nav.Start();
                    }
                    return;
                }
                if (type == "openDocByName")
                {
                    string docName = GetStr(msg, "docName");
                    if (!string.IsNullOrEmpty(docName))
                    {
                        SourceInfo si = _ctx.Sources.Resolve(
                            new ChatReference { FileName = docName, Title = docName },
                            _ctx.Settings.OneNoteDataDir);
                        Thread nav = new Thread(delegate() { if (_ctx.Navigator != null) _ctx.Navigator.Navigate(si); });
                        nav.SetApartmentState(ApartmentState.STA);
                        nav.IsBackground = true;
                        nav.Start();
                    }
                    return;
                }
                if (type == "ask")
                {
                    RunChatAsync(GetStr(msg, "question"), GetStr(msg, "scope"), null);
                    return;
                }
                if (type == "stopChat")
                {
                    if (_chatCts != null) { try { _chatCts.Cancel(); } catch { } }
                    PushToast("已停止本次回答生成");
                    return;
                }
                if (type == "pageAction")
                {
                    RunCurrentPageQuickActionAsync(GetStr(msg, "kind"));
                    return;
                }
                if (type == "newSession")
                {
                    CreateNewSession();
                    return;
                }
                if (type == "selectSession")
                {
                    SelectSession(GetStr(msg, "id"));
                    return;
                }
                if (type == "deleteSession")
                {
                    DeleteSession(GetStr(msg, "id"));
                    return;
                }
                if (type == "startIndex")
                {
                    if (_indexing)
                    {
                        CancelIndex();
                        PushToast("正在取消本次同步…");
                    }
                    else
                    {
                        bool force = msg.ContainsKey("force") && Convert.ToBoolean(msg["force"]);
                        StartIndexAsync(force);
                    }
                    return;
                }
                if (type == "cancelIndex")
                {
                    CancelIndex();
                    PushToast("正在取消本次同步…");
                    return;
                }
                if (type == "toggleEngine")
                {
                    ToggleEngineAsync();
                    return;
                }
                if (type == "openNotesFolder")
                {
                    OpenNotesFolder();
                    return;
                }
                if (type == "chooseNotesFolder")
                {
                    ChooseNotesFolder();
                    return;
                }
                if (type == "testConnection")
                {
                    TestConnectionAsync(GetStr(msg, "baseUrl"), GetStr(msg, "apiKey"), GetStr(msg, "model"));
                    return;
                }
                if (type == "saveSettings")
                {
                    LogSettingsSave("OnWebMessageReceived type=saveSettings");
                    SaveSettingsFromWeb(msg);
                    return;
                }
                if (type == "checkAddinHealth")
                {
                    CheckAddinHealthAsync(true);
                    return;
                }
                if (type == "runOneClickDiagnostics")
                {
                    RunOneClickDiagnosticsAsync();
                    return;
                }
                if (type == "copyDiagnostics")
                {
                    string diagText = GetStr(msg, "text");
                    if (!string.IsNullOrEmpty(diagText))
                    {
                        try
                        {
                            Clipboard.SetText(diagText);
                            PushToast("✓ 诊断信息已复制到剪贴板，可直接粘贴发送给开发者");
                        }
                        catch (Exception ex) { PushToast("复制失败：" + ex.Message); }
                    }
                    return;
                }
                if (type == "repairAddinHealth")
                {
                    RepairAddinHealthAsync();
                    return;
                }
                if (type == "exportDiagnostics")
                {
                    ExportDiagnosticsFromUi();
                    return;
                }
                if (type == "openLicenses")
                {
                    OpenLicensesFolder();
                    return;
                }
                if (type == "checkUpdate")
                {
                    CheckForUpdateAsync(false);
                    return;
                }
                if (type == "downloadUpdate")
                {
                    DownloadAndLaunchUpdateAsync();
                    return;
                }
                if (type == "openUpdateUrl")
                {
                    string u = _latestRelease != null && !string.IsNullOrEmpty(_latestRelease.ReleaseUrl)
                        ? _latestRelease.ReleaseUrl
                        : ("https://github.com/" + Theme.ReleaseRepo + "/releases");
                    try { UpdateService.OpenExternalUrl(u); }
                    catch (Exception ex) { PushToast("打开链接失败：" + ex.Message); }
                    return;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("WebMessage err: " + ex.Message);
                if (type == "saveSettings")
                {
                    LogSettingsSave("OnWebMessageReceived saveSettings EXCEPTION: " + ex.Message);
                    PushToast("保存失败：" + ex.Message);
                }
            }
        }

        private static string GetStr(Dictionary<string, object> d, string key)
        {
            if (d == null || !d.ContainsKey(key) || d[key] == null) return "";
            return Convert.ToString(d[key]);
        }

        // ---- 状态推送 ----

        internal static string MergePendingTab(string existingPending, string requestedMapped)
        {
            return OneNoteBridge.MergePendingTab(existingPending, requestedMapped);
        }

        public void PushFullInitialState()
        {
            PushWindowMode(_host.IsDockedMode, _host.IsExpandedMode);
            PushSettings();
            PushScopes();
            PushChatState();
            PushEngineAndStats(null);
            PollCurrentOneNotePage();
            RefreshStatsAsync();
            try
            {
                string navFileTab = OneNoteBridge.ConsumeNavigationRequest();
                if (!string.IsNullOrEmpty(navFileTab))
                    _pendingTab = MergePendingTab(_pendingTab, navFileTab);
            }
            catch { }
            string initialTab = !string.IsNullOrEmpty(_pendingTab)
                ? _pendingTab
                : (!string.IsNullOrEmpty(_host.CurrentPage) ? _host.CurrentPage : "chat");
            _pendingTab = null;
            if (!string.IsNullOrEmpty(initialTab) && initialTab != "chat")
                SwitchTab(initialTab);
            else
                OneNoteBridge.LogNavTrace("WebSidebarController.PushFullInitialState ready=" + _ready + " finalTab=" + _activeTab);
            ConsumeAndRunRibbonAiTask();
            if (!_startupUpdateChecked)
            {
                _startupUpdateChecked = true;
                Task.Run(delegate
                {
                    Thread.Sleep(8000);
                    if (!_disposed) CheckForUpdateAsync(true);
                });
            }
        }

        public void SwitchTab(string tab)
        {
            if (tab == "ai_task")
            {
                if (!_ready)
                {
                    _pendingTab = "chat";
                    OneNoteBridge.LogNavTrace("WebSidebarController.SwitchTab requested=ai_task mapped=chat ready=False finalTab=(deferred)");
                    return;
                }
                _activeTab = "chat";
                OneNoteBridge.LogNavTrace("WebSidebarController.SwitchTab requested=ai_task mapped=chat ready=True finalTab=chat");
                PostToWeb(new Dictionary<string, object> { { "type", "switchTab" }, { "tab", "chat" } });
                ConsumeAndRunRibbonAiTask();
                return;
            }
            string mapped = (tab == "kb" || tab == "settings" || tab == "history") ? tab : "chat";
            if (!_ready)
            {
                _pendingTab = MergePendingTab(_pendingTab, mapped);
                OneNoteBridge.LogNavTrace("WebSidebarController.SwitchTab requested=" + tab + " mapped=" + mapped + " ready=False pendingTab=" + _pendingTab + " finalTab=(deferred)");
                return;
            }
            _activeTab = mapped;
            OneNoteBridge.LogNavTrace("WebSidebarController.SwitchTab requested=" + tab + " mapped=" + mapped + " ready=True finalTab=" + mapped);
            PostToWeb(new Dictionary<string, object> { { "type", "switchTab" }, { "tab", mapped } });
            if (mapped == "kb") RefreshStatsAsync();
            else if (mapped == "settings") { PushSettings(); CheckAddinHealthAsync(false); }
        }

        public void PushToast(string message)
        {
            if (string.IsNullOrEmpty(message)) return;
            PostToWeb(new Dictionary<string, object> { { "type", "toast" }, { "message", message } });
        }

        public void PushWindowMode(bool docked, bool expanded)
        {
            PostToWeb(new Dictionary<string, object>
            {
                { "type", "windowMode" },
                { "docked", docked },
                { "expanded", expanded }
            });
        }

        public void PushScopes()
        {
            HashSet<string> nbs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                string dir = _ctx.Settings.OneNoteDataDir;
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                {
                    string[] subs = Directory.GetDirectories(dir);
                    for (int i = 0; i < subs.Length; i++) nbs.Add(new DirectoryInfo(subs[i]).Name);
                }
            }
            catch { }
            try
            {
                List<string> mapped = new OneNotePageMap().ListNotebooks();
                for (int i = 0; i < mapped.Count; i++) nbs.Add(mapped[i]);
            }
            catch { }
            List<string> sorted = new List<string>(nbs);
            sorted.Sort(StringComparer.CurrentCultureIgnoreCase);
            PostToWeb(new Dictionary<string, object>
            {
                { "type", "scopes" },
                { "notebooks", sorted }
            });
        }

        public void PushEngineAndStats(KnowledgeStatsResult stats)
        {
            if (stats != null) _kbState.ApplyStats(stats, _host.EngineUp, _host.EngineStarting);
            else _kbState.UpdateEngine(_host.EngineUp, _host.EngineStarting);
            PushKbSnapshot();
        }

        private void PushKbSnapshot()
        {
            KbUiSnapshot snap = _kbState.BuildSnapshot();
            _ctx.NoteCount = snap.EngineIndexedCount;

            List<Dictionary<string, object>> rows = new List<Dictionary<string, object>>();
            for (int i = 0; i < snap.Notebooks.Count; i++)
            {
                KbNotebookSnapshot n = snap.Notebooks[i];
                rows.Add(new Dictionary<string, object>
                {
                    { "name", n.Name ?? "" },
                    { "indexed", n.Indexed },
                    { "total", n.Total },
                    { "failed", n.Failed },
                    { "status", n.Status ?? "" }
                });
            }

            PostToWeb(new Dictionary<string, object>
            {
                { "type", "engineAndStats" },
                { "kbPhase", snap.PhaseKey },
                { "engineState", snap.EngineState },
                { "noteCount", snap.EngineIndexedCount },
                { "localCount", snap.LocalExportedCount },
                { "notebookCount", snap.NotebookCount },
                { "lastSyncText", snap.LastSyncText },
                { "pillText", snap.PillText },
                { "engineBadgeText", snap.EngineBadgeText },
                { "subMetaText", snap.SubMetaText },
                { "statusLine", snap.StatusLine },
                { "showProgress", snap.ShowProgress },
                { "progressPercent", snap.ProgressPercent },
                { "progressText", snap.ProgressText },
                { "syncButtonText", snap.SyncButtonText },
                { "syncButtonDisabled", snap.SyncButtonDisabled },
                { "notebooks", rows }
            });
        }

        public void RefreshStatsAsync()
        {
            if (Interlocked.CompareExchange(ref _statsRefreshInFlight, 1, 0) != 0)
            {
                Interlocked.Exchange(ref _statsRefreshPending, 1);
                return;
            }
            string dir = _ctx.Settings.OneNoteDataDir;
            Task.Run(delegate
            {
                try
                {
                    if (_host.EngineUp && _ctx.Client != null && !_ctx.Client.IsLoggedIn)
                    {
                        try { _ctx.Client.EnsureLogin(); } catch { }
                    }
                    string target = string.IsNullOrEmpty(_ctx.State.KnowledgeBaseId)
                        ? _ctx.Settings.KnowledgeBaseName : _ctx.State.KnowledgeBaseId;
                    KnowledgeStatsResult r = _ctx.Stats.Compute(dir, target, _ctx.Client, _ctx.Settings.KnowledgeBaseName);

                    if (r.EngineReachable && r.IndexedDocs == 0 && r.LocalPages > 0)
                    {
                        string healedKbId = _ctx.State.KnowledgeBaseId;
                        if (!string.IsNullOrEmpty(healedKbId) && !string.Equals(target, healedKbId, StringComparison.OrdinalIgnoreCase))
                        {
                            r = _ctx.Stats.Compute(dir, healedKbId, _ctx.Client, _ctx.Settings.KnowledgeBaseName);
                        }
                        if (r.EngineReachable && r.IndexedDocs == 0 && !string.IsNullOrEmpty(r.PopulatedSiblingKbId) && r.PopulatedSiblingDocs > 0)
                        {
                            bool sibIsQwen = !string.IsNullOrEmpty(r.PopulatedSiblingKbName) &&
                                r.PopulatedSiblingKbName.IndexOf("qwen", StringComparison.OrdinalIgnoreCase) >= 0;
                            bool canRestoreQwen = sibIsQwen && _ctx.Settings.UseLocalEmbedding &&
                                LocalEmbeddingSetup.ModelDownloaded(new AppSettings
                                {
                                    UseLocalEmbedding = true,
                                    EmbeddingModel = LocalEmbeddingSetup.QwenModelName
                                });
                            bool sameModelOrBase = !string.IsNullOrEmpty(r.PopulatedSiblingKbName) &&
                                ((!string.IsNullOrEmpty(_ctx.Settings.EmbeddingModel) &&
                                  r.PopulatedSiblingKbName.IndexOf(_ctx.Settings.EmbeddingModel, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                 string.Equals(r.PopulatedSiblingKbName, _ctx.Settings.KnowledgeBaseName, StringComparison.OrdinalIgnoreCase));

                            if (canRestoreQwen)
                            {
                                _ctx.Settings.EmbeddingModel = LocalEmbeddingSetup.QwenModelName;
                                _ctx.Settings.EmbeddingDimension = LocalEmbeddingSetup.QwenDimension;
                                try { _ctx.Store.Save(_ctx.Settings); } catch { }
                                _ctx.State.KnowledgeBaseId = r.PopulatedSiblingKbId;
                                _ctx.State.Save();
                                KnowledgeStats.LogDiagnostic("AutoHeal restored Qwen3 KB=" + r.PopulatedSiblingKbId +
                                    " docs=" + r.PopulatedSiblingDocs);
                                PushSettings();
                                r = _ctx.Stats.Compute(dir, r.PopulatedSiblingKbId, _ctx.Client, _ctx.Settings.KnowledgeBaseName);
                            }
                            else if (sameModelOrBase)
                            {
                                _ctx.State.KnowledgeBaseId = r.PopulatedSiblingKbId;
                                _ctx.State.Save();
                                KnowledgeStats.LogDiagnostic("AutoHeal restored matching KB=" + r.PopulatedSiblingKbId +
                                    " docs=" + r.PopulatedSiblingDocs);
                                r = _ctx.Stats.Compute(dir, r.PopulatedSiblingKbId, _ctx.Client, _ctx.Settings.KnowledgeBaseName);
                            }
                        }

                        if (r.IndexedDocs == 0 && _zeroStatsRetryCount < 3)
                        {
                            _zeroStatsRetryCount++;
                            Task.Run(delegate
                            {
                                Thread.Sleep(3000);
                                if (!_disposed) RefreshStatsAsync();
                            });
                        }
                    }
                    else if (r.EngineReachable && r.IndexedDocs > 0)
                    {
                        _zeroStatsRetryCount = 0;
                    }

                    PushEngineAndStats(r);
                    PushScopes();
                }
                catch { }
                finally
                {
                    Interlocked.Exchange(ref _statsRefreshInFlight, 0);
                    if (Interlocked.Exchange(ref _statsRefreshPending, 0) == 1 && !_disposed)
                        RefreshStatsAsync();
                }
            });
        }

        // ---- OneNote 当前页面实时感知 & Ribbon AI 动作消费 ----

        private void PollCurrentOneNotePage()
        {
            if (_disposed || !_ready) return;
            // 兜底消费 Ribbon 导航请求：确保「设置 / 知识库」按钮即使被 UIPI 拦截广播也能切到对应标签页
            try
            {
                if (File.Exists(OneNoteBridge.RibbonNavFilePath))
                {
                    string navTab = OneNoteBridge.ConsumeNavigationRequest();
                    if (!string.IsNullOrEmpty(navTab) && _host != null && !_host.IsDisposed)
                    {
                        OneNoteBridge.LogNavTrace("WebSidebarController.Poll nav fallback tab=" + navTab);
                        _host.BeginInvoke((Action)delegate
                        {
                            try { _host.ActivatePanel(navTab); } catch { }
                        });
                    }
                }
            }
            catch { }

            // 兜底消费 Ribbon AI 任务文件：即使跨进程广播消息被 UIPI 拦截，也能在 1 秒内自动拉起并执行
            try
            {
                if (!_streaming && File.Exists(OneNoteBridge.RibbonTaskFilePath))
                {
                    if (_host != null && !_host.IsDisposed)
                    {
                        _host.BeginInvoke((Action)delegate
                        {
                            try
                            {
                                _host.ActivatePanel("chat");
                                ConsumeAndRunRibbonAiTask();
                            }
                            catch { }
                        });
                    }
                }
            }
            catch { }

            if (_pagePolling) return;
            _pagePolling = true;
            Task.Run(delegate
            {
                try
                {
                    // 双门槛：先确认 OneNote 主编辑窗口已打开，且后台轮询只走 Connect.dll 内存管道，绝不外部 COM 激活
                    bool oneNoteOpen = OneNoteDockTracker.IsMainOneNoteWindowOpen();
                    OneNoteCurrentPage meta = oneNoteOpen
                        ? OneNoteComService.GetCurrentPageMetaViaBridgeOnly()
                        : new OneNoteCurrentPage { Ok = false };
                    string pid = meta.Ok ? (meta.PageId ?? "") : "";
                    string title = meta.Ok ? (meta.Title ?? "") : "";
                    string notebook = meta.Ok ? (meta.Notebook ?? "") : "";
                    string section = meta.Ok ? (meta.Section ?? "") : "";
                    string metaSource = string.IsNullOrEmpty(section) ? "bridge(no-sec)" : "bridge";
                    if (meta.Ok && string.IsNullOrEmpty(section) &&
                        (!string.IsNullOrEmpty(pid) || !string.IsNullOrEmpty(title)) &&
                        (pid != _lastSensedPageId || title != _lastSensedPageTitle))
                    {
                        try
                        {
                            OneNotePageMap pageMap = new OneNotePageMap();
                            pageMap.Load();
                            PageMapEntry entry = pageMap.ResolveBreadcrumbFallback(pid, title);
                            if (entry != null)
                            {
                                if (string.IsNullOrEmpty(section) && !string.IsNullOrEmpty(entry.Section))
                                    section = entry.Section;
                                if (string.IsNullOrEmpty(notebook) && !string.IsNullOrEmpty(entry.Notebook))
                                    notebook = entry.Notebook;
                                if (!string.IsNullOrEmpty(section))
                                    metaSource = "page_map";
                            }
                        }
                        catch { }
                    }
                    if (pid != _lastSensedPageId || title != _lastSensedPageTitle ||
                        section != _lastSensedSection || oneNoteOpen != _lastSensedOneNoteRunning)
                    {
                        _lastSensedPageId = pid;
                        _lastSensedPageTitle = title;
                        _lastSensedSection = section;
                        _lastSensedOneNoteRunning = oneNoteOpen;
                        OneNoteSourceNavigator.Log("CurrentPage meta | ok=" + meta.Ok +
                            " | onOpen=" + oneNoteOpen +
                            " | source=" + metaSource +
                            " | title=" + (string.IsNullOrEmpty(title) ? "(空)" : title) +
                            " | notebook=" + (string.IsNullOrEmpty(notebook) ? "(空)" : notebook) +
                            " | section=" + (string.IsNullOrEmpty(section) ? "(空)" : section) +
                            " | pageId=" + (string.IsNullOrEmpty(pid) ? "(空)" : pid));
                        PostToWeb(new Dictionary<string, object>
                        {
                            { "type", "currentPage" },
                            { "ok", meta.Ok },
                            { "oneNoteRunning", oneNoteOpen },
                            { "pageId", pid },
                            { "title", title },
                            { "notebook", notebook },
                            { "section", section }
                        });
                    }
                }
                catch { }
                finally { _pagePolling = false; }
            });
        }

        public void ConsumeAndRunRibbonAiTask()
        {
            if (_streaming) { PushToast("请等待当前回答完成后再执行 AI 任务"); return; }
            RibbonAiTaskPayload task = OneNoteBridge.ConsumeRibbonTask();
            if (task == null || string.IsNullOrWhiteSpace(task.Content)) return;
            PostToWeb(new Dictionary<string, object> { { "type", "switchTab" }, { "tab", "chat" } });
            ExecutePageTask(task.TaskKind, task.Title, task.Content);
        }

        private void RunCurrentPageQuickActionAsync(string kind)
        {
            if (_streaming) { PushToast("请等待当前回答完成后再操作"); return; }
            PushToast("正在读取左侧 OneNote 当前页面…");
            Task.Run(delegate
            {
                OneNoteCurrentPage pg = OneNoteComService.GetCurrentPage();
                if (!pg.Ok || string.IsNullOrWhiteSpace(pg.Markdown))
                {
                    PushToast(string.IsNullOrEmpty(pg.Error) ? "当前 OneNote 页面为空，请先打开一页有内容的笔记" : pg.Error);
                    return;
                }
                ExecutePageTask(kind, pg.Title, pg.Markdown);
            });
        }

        private void ExecutePageTask(string kind, string pageTitle, string rawMarkdown)
        {
            string title = string.IsNullOrEmpty(pageTitle) ? "当前笔记" : pageTitle;
            string clipped = rawMarkdown.Length > 10000 ? rawMarkdown.Substring(0, 10000) : rawMarkdown;

            if (kind == "relate")
            {
                // 关联旧笔记：使用独立的一次性引擎会话标识 __relate_page__，绝不污染当前多轮会话上下文
                string seed = title + " " + (clipped.Length > 180 ? clipped.Substring(0, 180) : clipped);
                RunChatAsync("查找与当前页面《" + title + "》最相关的历史笔记并对比异同", "__relate_page__", seed);
                return;
            }

            string displayPrompt;
            string fullPrompt;
            if (kind == "todo")
            {
                displayPrompt = "☑️ 提取待办事项：《" + title + "》";
                fullPrompt = "请根据我当前正在看的 OneNote 笔记《" + title + "》，提取出所有明确的待办事项（用 `- [ ]` 复选框列表输出），并标出关键时间或风险点：\n\n" + clipped;
            }
            else if (kind == "polish")
            {
                displayPrompt = "🪄 润色并结构化排版：《" + title + "》";
                fullPrompt = "请帮我把以下 OneNote 笔记《" + title + "》润色整理为结构清晰的 Markdown（合理运用二级标题、要点列表或对比表格，不篡改原始事实，方便我一键插回笔记）：\n\n" + clipped;
            }
            else
            {
                displayPrompt = "✨ 总结核心要点：《" + title + "》";
                fullPrompt = "请精炼总结我当前 OneNote 页面《" + title + "》的核心结论、关键数据与后续关注点：\n\n" + clipped;
            }

            RunChatAsync(displayPrompt, "__direct_context__", fullPrompt);
        }

        private void InsertMarkdownToOneNoteAsync(string markdown)
        {
            if (string.IsNullOrWhiteSpace(markdown)) return;
            PushToast("正在写入左侧 OneNote 页面…");
            Task.Run(delegate
            {
                MarkdownActionResult res = LiveMarkdownEngine.InsertMarkdownToActivePage(markdown);
                PushToast(res.Message);
            });
        }

        // ---- 多会话聊天管理与流式 RAG 问答 ----

        private void EnsureActiveSession()
        {
            if (_historyData.Sessions == null) _historyData.Sessions = new List<ChatHistorySessionDto>();
            _activeSession = null;
            for (int i = 0; i < _historyData.Sessions.Count; i++)
            {
                if (_historyData.Sessions[i].Id == _historyData.ActiveSessionId)
                {
                    _activeSession = _historyData.Sessions[i];
                    break;
                }
            }
            if (_activeSession == null)
            {
                if (_historyData.Sessions.Count > 0)
                {
                    _activeSession = _historyData.Sessions[0];
                    _historyData.ActiveSessionId = _activeSession.Id;
                }
                else
                {
                    _activeSession = new ChatHistorySessionDto
                    {
                        Id = Guid.NewGuid().ToString("N"),
                        Title = "新对话",
                        UpdatedTicks = DateTime.Now.Ticks,
                        Messages = new List<ChatHistoryMessageDto>()
                    };
                    _historyData.Sessions.Insert(0, _activeSession);
                    _historyData.ActiveSessionId = _activeSession.Id;
                }
            }
        }

        private void CreateNewSession()
        {
            if (_streaming) { PushToast("请先停止当前生成再新建对话"); return; }
            if (_activeSession != null && (_activeSession.Messages == null || _activeSession.Messages.Count == 0))
            {
                SwitchTab("chat");
                PushToast("当前已是新对话");
                return;
            }
            _activeSession = new ChatHistorySessionDto
            {
                Id = Guid.NewGuid().ToString("N"),
                Title = "新对话",
                UpdatedTicks = DateTime.Now.Ticks,
                Messages = new List<ChatHistoryMessageDto>()
            };
            _historyData.Sessions.Insert(0, _activeSession);
            _historyData.ActiveSessionId = _activeSession.Id;
            _historyStore.Save(_historyData);
            SwitchTab("chat");
            PushChatState();
        }

        private void SelectSession(string id)
        {
            if (_streaming || string.IsNullOrEmpty(id)) return;
            for (int i = 0; i < _historyData.Sessions.Count; i++)
            {
                if (_historyData.Sessions[i].Id == id)
                {
                    _activeSession = _historyData.Sessions[i];
                    _historyData.ActiveSessionId = id;
                    _historyStore.Save(_historyData);
                    SwitchTab("chat");
                    PushChatState();
                    return;
                }
            }
        }

        private void DeleteSession(string id)
        {
            if (_streaming || string.IsNullOrEmpty(id)) return;
            _historyData.Sessions.RemoveAll(delegate(ChatHistorySessionDto x) { return x.Id == id; });
            EnsureActiveSession();
            _historyStore.Save(_historyData);
            PushChatState();
        }

        private void PushChatState()
        {
            List<Dictionary<string, object>> msgs = new List<Dictionary<string, object>>();
            if (_activeSession != null && _activeSession.Messages != null)
            {
                for (int i = 0; i < _activeSession.Messages.Count; i++)
                {
                    ChatHistoryMessageDto m = _activeSession.Messages[i];
                    List<Dictionary<string, object>> srcs = new List<Dictionary<string, object>>();
                    if (m.Sources != null)
                    {
                        for (int s = 0; s < m.Sources.Count; s++)
                        {
                            ChatHistorySourceDto sd = m.Sources[s];
                            srcs.Add(new Dictionary<string, object>
                            {
                                { "label", sd.Label ?? "" },
                                { "pageId", sd.PageId ?? "" },
                                { "pageHint", sd.PageHint ?? "" },
                                { "rawTitle", sd.RawTitle ?? "" },
                                { "notebook", sd.Notebook ?? "" },
                                { "section", sd.Section ?? "" },
                                { "filePath", sd.FilePath ?? "" }
                            });
                        }
                    }
                    msgs.Add(new Dictionary<string, object>
                    {
                        { "role", m.Role ?? "ai" },
                        { "content", m.Content ?? "" },
                        { "isError", m.IsError },
                        { "hideActions", m.HideActions },
                        { "sources", srcs }
                    });
                }
            }

            List<Dictionary<string, object>> sessList = new List<Dictionary<string, object>>();
            for (int i = 0; i < _historyData.Sessions.Count; i++)
            {
                ChatHistorySessionDto s = _historyData.Sessions[i];
                DateTime dt = s.UpdatedTicks > 0 ? new DateTime(s.UpdatedTicks) : DateTime.Now;
                sessList.Add(new Dictionary<string, object>
                {
                    { "id", s.Id },
                    { "title", string.IsNullOrEmpty(s.Title) ? "新对话" : s.Title },
                    { "count", s.Messages != null ? s.Messages.Count : 0 },
                    { "timeText", dt.Date == DateTime.Today ? dt.ToString("今天 HH:mm") : dt.ToString("MM-dd HH:mm") }
                });
            }

            PostToWeb(new Dictionary<string, object>
            {
                { "type", "chatState" },
                { "activeSessionId", _activeSession != null ? _activeSession.Id : "" },
                { "messages", msgs },
                { "sessions", sessList },
                { "streaming", _streaming },
                { "thinkingStage", _pendingThinkingStage }
            });
        }

        private void RunChatAsync(string displayQuestion, string scope, string overrideGroundedPrompt)
        {
            if (_streaming || string.IsNullOrWhiteSpace(displayQuestion)) return;

            if (!_ctx.Settings.UseOllama && string.IsNullOrEmpty(_ctx.Settings.LlmApiKey))
            {
                PushToast("请先在「设置」中填写大模型 API Key");
                SwitchTab("settings");
                return;
            }

            EnsureActiveSession();
            if (_activeSession.Messages.Count == 0 || _activeSession.Title == "新对话")
                _activeSession.Title = ChatHistoryStore.SummarizeTitle(displayQuestion);

            ChatHistoryMessageDto userMsg = new ChatHistoryMessageDto
            {
                Id = Guid.NewGuid().ToString("N"),
                Role = "user",
                Content = displayQuestion,
                TimestampTicks = DateTime.Now.Ticks
            };
            ChatHistoryMessageDto aiMsg = new ChatHistoryMessageDto
            {
                Id = Guid.NewGuid().ToString("N"),
                Role = "ai",
                Content = "",
                TimestampTicks = DateTime.Now.Ticks,
                Sources = new List<ChatHistorySourceDto>()
            };
            _activeSession.Messages.Add(userMsg);
            _activeSession.Messages.Add(aiMsg);
            _activeSession.UpdatedTicks = DateTime.Now.Ticks;
            _historyStore.Save(_historyData);

            _streaming = true;
            _pendingStreamText = "";
            _pendingThinkingStage = "正在准备本机检索引擎…";
            _streamStartedUtc = DateTime.UtcNow;
            _directInputChars = 0;
            _lastElapsedHintSec = 0;
            _chatCts = new CancellationTokenSource();
            CancellationToken token = _chatCts.Token;

            PushChatState();
            _host.Invoke((Action)delegate { _streamFlushTimer.Start(); });

            Task.Run(delegate
            {
                int retrievedSourceCount = 0;
                try
                {
                    bool hasPriorTurns = _activeSession != null && _activeSession.Messages != null && _activeSession.Messages.Count > 2;
                    bool routeCurrentPageToMeta = ChatGrounding.ShouldRouteCurrentPageToMetaHistory(scope, overrideGroundedPrompt, displayQuestion, hasPriorTurns);
                    if ((scope == "__direct_context__" || scope == "__current_page__") && !routeCurrentPageToMeta)
                    {
                        string directPrompt = overrideGroundedPrompt;
                        if (scope == "__current_page__")
                        {
                            _pendingThinkingStage = "正在读取左侧 OneNote 当前页面…";
                            _streamDirty = true;
                            OneNoteCurrentPage cur = OneNoteComService.GetCurrentPage();
                            if (!cur.Ok || string.IsNullOrWhiteSpace(cur.Markdown))
                                throw new InvalidOperationException(string.IsNullOrEmpty(cur.Error) ? "未读取到当前页面正文" : cur.Error);
                            string clippedCur = cur.Markdown.Length > 12000 ? cur.Markdown.Substring(0, 12000) : cur.Markdown;
                            directPrompt = "以下是用户当前正在 OneNote 中编辑的页面《" + (cur.Title ?? "当前页") + "》的完整正文，请严格基于该正文回答用户问题，不要编造不存在的信息。\n\n" +
                                           "【当前页面正文】\n" + clippedCur + "\n\n【用户问题】\n" + displayQuestion;
                        }
                        _directInputChars = string.IsNullOrEmpty(directPrompt) ? 0 : directPrompt.Length;
                        _streamStartedUtc = DateTime.UtcNow;
                        _lastElapsedHintSec = 0;
                        _pendingThinkingStage = _directInputChars > 2500
                            ? string.Format("正在阅读当前笔记（约 {0} 字）并生成结果…", _directInputChars)
                            : "正在阅读当前笔记并生成结果…";
                        _streamDirty = true;

                        StringBuilder directAcc = new StringBuilder();
                        string directErr = StreamDirectLlmChat(directPrompt, delegate(string delta)
                        {
                            directAcc.Append(delta);
                            _pendingStreamText = directAcc.ToString();
                            _streamDirty = true;
                        }, token);

                        if (token.IsCancellationRequested)
                        {
                            string partialCancelled = directAcc.ToString();
                            if (string.IsNullOrEmpty(partialCancelled))
                            {
                                aiMsg.Content = "已停止生成，未产出正文";
                                aiMsg.Sources = new List<ChatHistorySourceDto>();
                                aiMsg.HideActions = true;
                            }
                            else
                            {
                                aiMsg.Content = partialCancelled;
                                aiMsg.HideActions = false;
                            }
                            return;
                        }

                        if (!string.IsNullOrEmpty(directErr))
                        {
                            string partialDirect = directAcc.ToString();
                            if (string.IsNullOrEmpty(partialDirect))
                            {
                                aiMsg.IsError = true;
                                aiMsg.Content = "⚠️ 模型调用失败：" + directErr;
                            }
                            else
                            {
                                aiMsg.IsError = false;
                                aiMsg.Content = partialDirect + "\n\n⚠ 回答因网络中断被截断（" + directErr + "）";
                            }
                        }
                        else
                        {
                            string finalDirect = directAcc.ToString();
                            if (string.IsNullOrEmpty(finalDirect))
                            {
                                aiMsg.Content = "（未返回内容）";
                                aiMsg.HideActions = true;
                            }
                            else
                            {
                                aiMsg.Content = finalDirect;
                            }
                            aiMsg.Sources = new List<ChatHistorySourceDto>();
                        }
                        return;
                    }

                    if (_ctx.Settings.UseLocalEmbedding && !LocalEmbeddingSetup.IsPrepared(_ctx.Settings))
                    {
                        _pendingThinkingStage = "正在唤醒内置离线向量模型…";
                        _streamDirty = true;
                        LocalEmbeddingSetup.Prepare(_ctx.Settings, null, token);
                    }

                    if (!_ctx.Engine.IsAlreadyUp())
                    {
                        _pendingThinkingStage = "正在启动本机检索引擎…";
                        _streamDirty = true;
                        _ctx.Engine.Start();
                        if (!_ctx.Engine.WaitHealthy(60))
                            throw new InvalidOperationException("本机引擎未能就绪，请到「知识库」检查状态");
                    }

                    _ctx.Client.Login();
                    string embId = _ctx.Client.EnsureEmbeddingModel();
                    bool createdKb;
                    string kbId = _ctx.Client.EnsureKnowledgeBaseEx(
                        _ctx.Settings.KnowledgeBaseName, embId, _ctx.Settings.EmbeddingModel, out createdKb);
                    _ctx.State.KnowledgeBaseId = kbId;
                    _ctx.State.Save();

                    if (string.IsNullOrEmpty(_activeSession.EngineSessionId))
                        _activeSession.EngineSessionId = _ctx.Client.CreateSession(_activeSession.Title);

                    bool isRelatePage = (scope == "__relate_page__");
                    string targetEngineSessionId = isRelatePage
                        ? _ctx.Client.CreateSession("关联旧笔记")
                        : _activeSession.EngineSessionId;

                    bool hasNotebookScope = !string.IsNullOrEmpty(scope)
                        && scope != "__direct_context__"
                        && scope != "__current_page__"
                        && scope != "__relate_page__";
                    bool isMetaFollowUp = string.IsNullOrEmpty(overrideGroundedPrompt)
                        && !isRelatePage
                        && !hasNotebookScope
                        && ChatGrounding.IsConversationMetaQuestion(displayQuestion, hasPriorTurns);

                    string groundedQuery;
                    List<ChatReference> retrieved = new List<ChatReference>();
                    if (isMetaFollowUp)
                    {
                        _pendingThinkingStage = "正在结合本轮对话上下文回答…";
                        _streamDirty = true;
                        groundedQuery = ChatGrounding.SanitizeForEngineQuery(displayQuestion);
                    }
                    else
                    {
                        _pendingThinkingStage = hasNotebookScope
                            ? ("正在检索笔记本「" + scope + "」内的笔记原文…")
                            : "正在检索本地笔记与表格原文…";
                        _streamDirty = true;
                        string searchQuery = !string.IsNullOrEmpty(overrideGroundedPrompt) ? overrideGroundedPrompt : displayQuestion;
                        string searchRoot = _ctx.Settings.OneNoteDataDir;

                        try { retrieved = _ctx.Client.SearchKnowledge(searchQuery, kbId); } catch { }
                        if (hasNotebookScope)
                        {
                            retrieved = ChatGrounding.FilterByNotebookScope(
                                retrieved, scope, _ctx.Sources, _ctx.Settings.OneNoteDataDir);
                        }

                        List<ChatReference> localHits = new List<ChatReference>();
                        if (hasNotebookScope)
                        {
                            string scopedDir = !string.IsNullOrEmpty(searchRoot) ? Path.Combine(searchRoot, scope) : "";
                            if (!string.IsNullOrEmpty(scopedDir) && Directory.Exists(scopedDir))
                                localHits = LocalNoteSearch.Search(scopedDir, searchQuery, 6);
                        }
                        else
                        {
                            localHits = LocalNoteSearch.Search(searchRoot, searchQuery, 4);
                        }

                        if (localHits.Count > 0)
                        {
                            List<ChatReference> merged = new List<ChatReference>(localHits);
                            if (retrieved != null)
                            {
                                for (int i = 0; i < retrieved.Count && merged.Count < 8; i++)
                                {
                                    ChatReference r = retrieved[i];
                                    if (r == null || string.IsNullOrWhiteSpace(r.Content)) continue;
                                    bool dup = false;
                                    for (int j = 0; j < merged.Count; j++)
                                        if (!string.IsNullOrEmpty(r.FileName) && string.Equals(r.FileName, merged[j].FileName, StringComparison.OrdinalIgnoreCase)) { dup = true; break; }
                                    if (!dup) merged.Add(r);
                                }
                            }
                            retrieved = merged;
                        }
                        if (retrieved != null) retrievedSourceCount = retrieved.Count;

                        // 指定笔记本范围时绝不走未过滤的引擎 ChatStream（否则引擎会越界检索全部知识库并输出其它笔记本来源）
                        if (hasNotebookScope)
                        {
                            if (retrieved == null || retrieved.Count == 0)
                            {
                                aiMsg.Content = "在当前选中的笔记本「" + scope + "」中未检索到与该问题相关的笔记内容。\n\n如需检索其他笔记本，请点击左下角范围切换为「📚 全部笔记」后重新提问；若刚在 OneNote 新增了笔记，请先到「知识库」点击「同步」。";
                                aiMsg.Sources = new List<ChatHistorySourceDto>();
                                return;
                            }

                            string scopedPrompt = ChatGrounding.BuildScopedQuery(scope, displayQuestion, retrieved);
                            string scopedSystem = "你是 OneNote 笔记助手 NoteRAG。用户已将检索范围严格限定在笔记本「" + scope + "」内。请严格仅基于提供的笔记片段回答，不要编造或引入范围外的信息；若片段中未提及用户所问内容，请直接说明在该笔记本中未找到相关记录。";
                            _directInputChars = scopedPrompt.Length;
                            _streamStartedUtc = DateTime.UtcNow;
                            _lastElapsedHintSec = 0;
                            _pendingThinkingStage = "正在仅基于「" + scope + "」内检索到的笔记生成回答…";
                            _streamDirty = true;

                            List<ChatHistorySourceDto> scopedSources = BuildChatHistorySources(retrieved);
                            StringBuilder scopedAcc = new StringBuilder();
                            string scopedErr = StreamDirectLlmChat(scopedSystem, scopedPrompt, delegate(string delta)
                            {
                                scopedAcc.Append(delta);
                                _pendingStreamText = scopedAcc.ToString();
                                _streamDirty = true;
                            }, token);

                            if (token.IsCancellationRequested)
                            {
                                string partialCancelled = scopedAcc.ToString();
                                if (string.IsNullOrEmpty(partialCancelled))
                                {
                                    aiMsg.Content = string.Format("已停止生成，未产出正文（已在「{0}」检索到 {1} 篇来源）", scope, scopedSources.Count);
                                    aiMsg.Sources = new List<ChatHistorySourceDto>();
                                    aiMsg.HideActions = true;
                                }
                                else
                                {
                                    aiMsg.Content = partialCancelled;
                                    aiMsg.Sources = scopedSources;
                                    aiMsg.HideActions = false;
                                }
                            }
                            else if (!string.IsNullOrEmpty(scopedErr))
                            {
                                string partialScoped = scopedAcc.ToString();
                                if (string.IsNullOrEmpty(partialScoped))
                                {
                                    aiMsg.IsError = true;
                                    aiMsg.Content = "⚠️ 模型调用失败：" + scopedErr;
                                    aiMsg.Sources = new List<ChatHistorySourceDto>();
                                }
                                else
                                {
                                    aiMsg.IsError = false;
                                    aiMsg.Content = partialScoped + "\n\n⚠ 回答因网络中断被截断（" + scopedErr + "）";
                                    aiMsg.Sources = scopedSources;
                                }
                            }
                            else
                            {
                                string finalScoped = scopedAcc.ToString();
                                if (string.IsNullOrEmpty(finalScoped))
                                {
                                    aiMsg.Content = "（未返回内容）";
                                    aiMsg.HideActions = true;
                                    aiMsg.Sources = new List<ChatHistorySourceDto>();
                                }
                                else
                                {
                                    aiMsg.Content = finalScoped;
                                    aiMsg.Sources = scopedSources;
                                }
                            }
                            return;
                        }

                        groundedQuery = ChatGrounding.BuildQuery(displayQuestion, retrieved);
                    }

                    _pendingThinkingStage = isMetaFollowUp ? "正在整理会话上下文回复…" : "正在结合笔记生成结构化回答…";
                    _streamDirty = true;

                    StringBuilder acc = new StringBuilder();
                    ChatAnswer ans = _ctx.Client.ChatStream(targetEngineSessionId, groundedQuery, kbId, delegate(ChatFrame f)
                    {
                        if (f != null && f.ResponseType == "answer" && f.Content != null)
                        {
                            acc.Append(f.Content);
                            _pendingStreamText = acc.ToString();
                            _streamDirty = true;
                        }
                    }, token);

                    List<ChatHistorySourceDto> finalSrcs = new List<ChatHistorySourceDto>();
                    if (!isMetaFollowUp && !ans.HasError)
                    {
                        List<ChatReference> cites = (ans.Sources != null && ans.Sources.Count > 0) ? ans.Sources : retrieved;
                        finalSrcs = BuildChatHistorySources(cites);
                    }

                    if (token.IsCancellationRequested)
                    {
                        string partialStopped = string.IsNullOrEmpty(ans.Text) ? acc.ToString() : ans.Text;
                        if (string.IsNullOrEmpty(partialStopped))
                        {
                            int srcCount = finalSrcs.Count > 0 ? finalSrcs.Count : retrievedSourceCount;
                            aiMsg.Content = srcCount > 0
                                ? string.Format("已停止生成，未产出正文（已检索到 {0} 篇来源）", srcCount)
                                : "已停止生成，未产出正文";
                            aiMsg.Sources = new List<ChatHistorySourceDto>();
                            aiMsg.HideActions = true;
                        }
                        else
                        {
                            aiMsg.Content = partialStopped;
                            aiMsg.Sources = finalSrcs;
                            aiMsg.HideActions = false;
                        }
                    }
                    else if (ans.Aborted)
                    {
                        string partial = string.IsNullOrEmpty(ans.Text) ? acc.ToString() : ans.Text;
                        string reasonSuffix = string.IsNullOrWhiteSpace(ans.AbortReason) ? "" : ("（" + ans.AbortReason.Trim() + "）");
                        if (string.IsNullOrEmpty(partial))
                        {
                            aiMsg.IsError = true;
                            aiMsg.HideActions = true;
                            aiMsg.Content = "⚠ 网络连接中断，未能收到模型回复" + reasonSuffix + "。请重试或检查模型服务网络连通性。";
                            aiMsg.Sources = new List<ChatHistorySourceDto>();
                        }
                        else
                        {
                            aiMsg.IsError = false;
                            aiMsg.Content = partial + "\n\n⚠ 回答因网络中断被截断" + reasonSuffix;
                            aiMsg.Sources = finalSrcs;
                        }
                    }
                    else if (ans.HasError)
                    {
                        aiMsg.IsError = true;
                        aiMsg.Content = string.IsNullOrEmpty(acc.ToString())
                            ? ("出错：" + ans.ErrorMessage)
                            : acc.ToString();
                    }
                    else
                    {
                        aiMsg.Content = string.IsNullOrEmpty(ans.Text) ? acc.ToString() : ans.Text;
                        if (string.IsNullOrEmpty(aiMsg.Content))
                        {
                            aiMsg.Content = "（未返回内容）";
                            aiMsg.HideActions = true;
                        }
                        aiMsg.Sources = finalSrcs;
                    }
                }
                catch (OperationCanceledException)
                {
                    if (string.IsNullOrEmpty(_pendingStreamText))
                    {
                        aiMsg.Content = retrievedSourceCount > 0
                            ? string.Format("已停止生成，未产出正文（已检索到 {0} 篇来源）", retrievedSourceCount)
                            : "已停止生成，未产出正文";
                        aiMsg.Sources = new List<ChatHistorySourceDto>();
                        aiMsg.HideActions = true;
                    }
                    else
                    {
                        aiMsg.Content = _pendingStreamText;
                    }
                }
                catch (Exception ex)
                {
                    aiMsg.IsError = true;
                    aiMsg.Content = "出错：" + ex.Message;
                }
                finally
                {
                    _streaming = false;
                    _activeSession.UpdatedTicks = DateTime.Now.Ticks;
                    _historyStore.Save(_historyData);
                    try
                    {
                        _host.BeginInvoke((Action)delegate
                        {
                            _streamFlushTimer.Stop();
                            PushChatState();
                        });
                    }
                    catch { }
                }
            });
        }

        private List<ChatHistorySourceDto> BuildChatHistorySources(List<ChatReference> cites)
        {
            List<ChatHistorySourceDto> finalSrcs = new List<ChatHistorySourceDto>();
            if (cites == null) return finalSrcs;
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < cites.Count; i++)
            {
                ChatReference cr = cites[i];
                if (cr == null || (string.IsNullOrEmpty(cr.Title) && string.IsNullOrEmpty(cr.FileName))) continue;
                SourceInfo si = _ctx.Sources.Resolve(cr, _ctx.Settings.OneNoteDataDir);
                string rawDisp = !string.IsNullOrEmpty(si.PageHint) ? si.PageHint : (si.RawTitle ?? "来源笔记");
                string displayLabel = OneNotePageLocator.NormalizeTitle(rawDisp);
                if (string.IsNullOrEmpty(displayLabel)) displayLabel = rawDisp;
                string key = (si.PageId ?? "") + "|" + displayLabel;
                if (!seen.Add(key)) continue;
                finalSrcs.Add(new ChatHistorySourceDto
                {
                    Label = displayLabel,
                    PageId = si.PageId,
                    PageHint = si.PageHint,
                    RawTitle = si.RawTitle,
                    Notebook = si.Notebook,
                    Section = si.Section,
                    FilePath = si.LocalPath
                });
            }
            return finalSrcs;
        }

        /// <summary>
        /// 当前页面总结/待办提取/润色/单页/限定笔记本问答：直连 OpenAI 兼容或 Ollama 流式对话接口，
        /// 避免被引擎按全局知识库二次检索覆盖或跨笔记本越界返回来源。
        /// </summary>
        private string StreamDirectLlmChat(string userPrompt, Action<string> onDelta, CancellationToken token)
        {
            return StreamDirectLlmChat(
                "你是 OneNote 笔记助手 NoteRAG。请严格基于用户提供的当前笔记正文进行总结、提取待办或润色排版，输出清晰、结构化的中文 Markdown，不要编造原文不存在的信息。",
                userPrompt,
                onDelta,
                token);
        }

        private string StreamDirectLlmChat(string systemPrompt, string userPrompt, Action<string> onDelta, CancellationToken token)
        {
            AppSettings s = _ctx.Settings;
            string baseUrl = s.UseOllama
                ? ((string.IsNullOrWhiteSpace(s.OllamaBaseUrl) ? "http://127.0.0.1:11434" : s.OllamaBaseUrl.Trim().TrimEnd('/')) + "/v1")
                : (string.IsNullOrWhiteSpace(s.LlmApiBase) ? "https://api.deepseek.com/v1" : s.LlmApiBase.Trim().TrimEnd('/'));
            if (baseUrl.EndsWith("/chat/completions", StringComparison.OrdinalIgnoreCase))
                baseUrl = baseUrl.Substring(0, baseUrl.Length - "/chat/completions".Length);
            string url = baseUrl + "/chat/completions";
            string model = string.IsNullOrWhiteSpace(s.ChatModel) ? "deepseek-chat" : s.ChatModel.Trim();
            string apiKey = s.UseOllama ? "" : (s.LlmApiKey ?? "");

            return DirectLlmSseParser.StreamOpenAiCompatible(
                url,
                apiKey,
                model,
                systemPrompt,
                userPrompt,
                onDelta,
                token);
        }

        private void FlushStreamDelta()
        {
            if (!_streaming) return;
            if (string.IsNullOrEmpty(_pendingStreamText) && _directInputChars > 0)
            {
                int sec = (int)Math.Floor((DateTime.UtcNow - _streamStartedUtc).TotalSeconds);
                if (sec >= _lastElapsedHintSec + 3 && sec >= 6)
                {
                    _lastElapsedHintSec = sec;
                    if (sec > 30)
                        _pendingThinkingStage = string.Format("长笔记内容较多，模型仍在整理中（已耗时 {0} 秒，可点「停止」中止）…", sec);
                    else if (sec >= 12)
                        _pendingThinkingStage = string.Format("长笔记正在分段整理排版中（已耗时 {0} 秒）…", sec);
                    else
                        _pendingThinkingStage = string.Format("正在阅读当前笔记（约 {0} 字）并生成结果（已耗时 {1} 秒）…", _directInputChars, sec);
                    _streamDirty = true;
                }
            }
            if (!_streamDirty) return;
            _streamDirty = false;
            PostToWeb(new Dictionary<string, object>
            {
                { "type", "streamDelta" },
                { "streaming", true },
                { "thinkingStage", _pendingThinkingStage },
                { "fullText", _pendingStreamText }
            });
        }

        // ---- 知识库同步与引擎控制 ----

        public void StartIndexAsync(bool forceRebuild)
        {
            if (_indexing) { PushToast("索引正在同步中，请稍候"); return; }

            string dir = _ctx.Settings.OneNoteDataDir;
            if (string.IsNullOrEmpty(dir))
            {
                dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "notes_cache");
                try { Directory.CreateDirectory(dir); } catch { }
                _ctx.Settings.OneNoteDataDir = dir;
                _ctx.Store.Save(_ctx.Settings);
                _ctx.Sources = new SourceResolver(dir);
            }

            _indexing = true;
            _indexCts = new CancellationTokenSource();
            CancellationToken token = _indexCts.Token;

            _kbState.UpdateEngine(_host.EngineUp, _host.EngineStarting);
            _kbState.BeginIndexing("正在检查本地向量引擎环境…");
            PushKbSnapshot();

            Task.Run(delegate
            {
                try
                {
                    if (_ctx.Settings.UseLocalEmbedding && !LocalEmbeddingSetup.IsPrepared(_ctx.Settings))
                    {
                        LocalEmbeddingSetup.Prepare(_ctx.Settings, delegate(LocalEmbeddingProgress lp)
                        {
                            int pct = lp.Percent >= 0 ? Math.Min(12, (int)(lp.Percent / 8.0) + 2) : 6;
                            _kbState.UpdateIndexingProgress(-1, -1, lp.Message ?? "正在准备本地离线向量模型…", pct, -1);
                            PushKbSnapshot();
                        }, token);
                    }

                    if (!_ctx.Engine.IsAlreadyUp())
                    {
                        _kbState.UpdateIndexingProgress(-1, -1, "正在启动本地检索引擎…", 10, -1);
                        PushKbSnapshot();
                        _ctx.Engine.Start();
                        if (!_ctx.Engine.WaitHealthy(75))
                            throw new InvalidOperationException("本地引擎启动超时");
                        _host.RefreshEngineState();
                    }

                    _kbState.UpdateEngine(true, false);
                    _kbState.UpdateIndexingProgress(-1, -1, "正在从 OneNote 增量导出最新页面与表格…", 14, -1);
                    PushKbSnapshot();

                    NoteExportService.Run(dir, delegate(string line)
                    {
                        if (!string.IsNullOrWhiteSpace(line))
                        {
                            _kbState.UpdateIndexingProgress(-1, -1, line.Trim(), 18, -1);
                            PushKbSnapshot();
                        }
                    }, token);

                    _ctx.Client.Login();
                    string embId = _ctx.Client.EnsureEmbeddingModel();
                    bool created;
                    string kbId = _ctx.Client.EnsureKnowledgeBaseEx(
                        _ctx.Settings.KnowledgeBaseName, embId, _ctx.Settings.EmbeddingModel, out created);
                    _ctx.State.KnowledgeBaseId = kbId;
                    _ctx.State.Save();

                    _ctx.Ingest.ForceRebuild = forceRebuild;
                    IngestResult res;
                    int lastDonePushed = -1;
                    try
                    {
                        res = _ctx.Ingest.IngestDirectory(dir, kbId, delegate(IngestProgress ip)
                        {
                            string stageMsg = ip.StageText ?? "正在写入本地向量库…";
                            if (ip.Total > 0 && ip.Done > 0)
                            {
                                string fname = string.IsNullOrEmpty(ip.CurrentFile) ? "" : ("：" + ip.CurrentFile);
                                stageMsg = string.Format("正在入库 {0}/{1} 篇{2}", ip.Done, ip.Total, fname);
                            }
                            int liveCount = -1;
                            if (ip.Done != lastDonePushed && ip.Done > 0 && (ip.Done == 1 || ip.Done % 8 == 0 || ip.Done == ip.Total))
                            {
                                lastDonePushed = ip.Done;
                                try
                                {
                                    List<KbDocument> liveDocs = _ctx.Client.ListKnowledge(kbId);
                                    if (liveDocs != null)
                                    {
                                        int readyNow = 0;
                                        for (int d = 0; d < liveDocs.Count; d++)
                                            if (liveDocs[d] != null && string.Equals(liveDocs[d].ParseStatus, "completed", StringComparison.OrdinalIgnoreCase))
                                                readyNow++;
                                        liveCount = readyNow;
                                    }
                                }
                                catch { }
                            }
                            _kbState.UpdateIndexingProgress(ip.Done, ip.Total, stageMsg, -1, liveCount);
                            PushKbSnapshot();
                        }, token);
                    }
                    finally { _ctx.Ingest.ForceRebuild = false; }

                    if (res.Cancelled || token.IsCancellationRequested)
                    {
                        _kbState.CancelIndexing("已取消本次同步", _ctx.Engine.IsAlreadyUp());
                        PushKbSnapshot();
                        PushToast("已取消本次同步");
                        return;
                    }

                    _ctx.State.LastIndexTime = DateTime.Now;
                    _ctx.State.Save();

                    int failCount = res.Failures == null ? 0 : res.Failures.Count;
                    string summary = string.Format("同步完成：新增 {0} 篇，更新 {1} 篇，未变跳过 {2} 篇（失败 {3} 篇 / 共 {4} 篇）",
                        res.Added, res.Updated, res.Skipped, failCount, res.Total);
                    _kbState.CompleteIndexing(_ctx.State.LastIndexTime, summary, res.Ok > 0 ? res.Ok : -1, true);
                    PushKbSnapshot();
                    PushToast(summary);
                }
                catch (OperationCanceledException)
                {
                    _kbState.CancelIndexing("已取消本次同步", _ctx.Engine.IsAlreadyUp());
                    PushKbSnapshot();
                    PushToast("已取消本次同步");
                }
                catch (Exception ex)
                {
                    _kbState.FailIndexing("同步未完成：" + ex.Message, _ctx.Engine.IsAlreadyUp());
                    PushKbSnapshot();
                    PushToast("同步失败：" + ex.Message);
                }
                finally
                {
                    _indexing = false;
                    RefreshStatsAsync();
                }
            });
        }

        public void CancelIndex()
        {
            if (_indexCts != null) { try { _indexCts.Cancel(); } catch { } }
        }

        private void ToggleEngineAsync()
        {
            if (_host.EngineUp)
            {
                Task.Run(delegate
                {
                    try { _ctx.Engine.Stop(); } catch { }
                    _host.RefreshEngineState();
                    PushToast("已停止本地检索引擎");
                });
            }
            else
            {
                _host.SetEngineStarting();
                PushEngineAndStats(null);
                Task.Run(delegate
                {
                    try
                    {
                        _ctx.Engine.Start();
                        if (_ctx.Engine.WaitHealthy(60)) PushToast("本地检索引擎已就绪");
                        else PushToast(string.IsNullOrEmpty(_ctx.Engine.LastStartError)
                            ? "引擎启动超时（60秒未响应），请到「设置」点击「一键诊断」复制信息"
                            : _ctx.Engine.LastStartError);
                    }
                    catch (Exception ex) { PushToast("启动失败：" + ex.Message); }
                    _host.RefreshEngineState();
                    RefreshStatsAsync();
                });
            }
        }

        // ---- 设置读写与目录选择 ----

        public void PushSettings()
        {
            AppSettings s = _ctx.Settings;
            string embedMode = !s.UseLocalEmbedding
                ? "remote"
                : (LocalEmbeddingSetup.IsQwenSelected(s) ? "qwen" : "bge");

            PostToWeb(new Dictionary<string, object>
            {
                { "type", "settingsData" },
                { "enableLiveMarkdown", s.EnableLiveMarkdown },
                { "enableMarkdownHotkeys", s.EnableMarkdownHotkeys },
                { "autoOpenOneNote", s.AutoOpenOneNote },
                { "autoStartWithOneNote", s.AutoStartWithOneNote },
                { "followOneNoteLifecycle", s.FollowOneNoteLifecycle },
                { "closeOneNoteOnExit", s.CloseOneNoteOnExit },
                { "dockToOneNote", s.DockToOneNote },
                { "reserveSpaceWhenOneNoteMaximized", s.ReserveSpaceWhenOneNoteMaximized },
                { "uiTheme", s.UiTheme ?? "system" },
                { "useOllama", s.UseOllama },
                { "llmApiBase", s.LlmApiBase ?? "" },
                { "llmApiKey", s.LlmApiKey ?? "" },
                { "chatModel", s.ChatModel ?? "" },
                { "ollamaBaseUrl", s.OllamaBaseUrl ?? "" },
                { "embedMode", embedMode },
                { "embeddingApiBase", s.EmbeddingApiBase ?? "" },
                { "embeddingApiKey", s.EmbeddingApiKey ?? "" },
                { "embeddingModel", s.EmbeddingModel ?? "" },
                { "embeddingDimension", s.EmbeddingDimension },
                { "oneNoteDataDir", s.OneNoteDataDir ?? "" },
                { "adminPassword", s.AdminPassword ?? "" },
                { "appVersion", Theme.AppVersion },
                { "editionLabel", Theme.EditionLabel }
            });
        }

        internal static bool ApplyAndSaveSettingsFromWeb(
            Dictionary<string, object> msg,
            AppSettings s,
            SettingsStore store,
            StateStore state,
            out string prevAdminPwd,
            out string newAdminPwd,
            out bool useOllama,
            out string apiKey,
            out string errorMessage)
        {
            return SettingsStore.TryApplyAndSaveWebSettings(
                msg, s, store,
                LocalEmbeddingSetup.DefaultBundledModelName,
                LocalEmbeddingSetup.QwenModelName,
                delegate
                {
                    if (state != null)
                    {
                        state.SecretsDpapiMigrated = true;
                        state.LegacyAdminPasswordRotated = true;
                        state.Save();
                    }
                },
                out prevAdminPwd, out newAdminPwd, out useOllama, out apiKey, out errorMessage);
        }

        private void SaveSettingsFromWeb(Dictionary<string, object> msg)
        {
            string prevAdminPwd, adminPwd, apiKey, errMsg;
            bool useOllama;
            if (!ApplyAndSaveSettingsFromWeb(msg, _ctx.Settings, _ctx.Store, _ctx.State,
                out prevAdminPwd, out adminPwd, out useOllama, out apiKey, out errMsg))
            {
                PushToast(errMsg);
                return;
            }

            try
            {
                AppSettings s = _ctx.Settings;
                if (!string.IsNullOrEmpty(adminPwd) &&
                    !string.Equals(adminPwd, prevAdminPwd, StringComparison.Ordinal) &&
                    !string.IsNullOrEmpty(prevAdminPwd) &&
                    _host.EngineUp)
                {
                    Task.Run(delegate
                    {
                        string pwdErr;
                        bool okPwd = _ctx.Client.ChangePassword(prevAdminPwd, adminPwd, out pwdErr);
                        if (!okPwd)
                            PushToast("配置已加密保存，但同步修改引擎口令未成功：" + pwdErr);
                    });
                }

                _ctx.Sources = new SourceResolver(s.OneNoteDataDir);
                _host.RefreshMarkdownHotkeys();
                _host.ApplyDockSettingNow(s.DockToOneNote, false);
                // 同步通知 OneNote 内的 Connect.dll 立即刷新 Ribbon 开关与热键
                Task.Run(delegate { OneNoteBridge.Call(new BridgeRequest { Action = "refresh_settings" }, 180); });
                PushSettings();
                if (!useOllama && string.IsNullOrEmpty(apiKey))
                    PushToast("✓ 偏好已保存（提示：AI 对话前请填写大模型 API Key）");
                else
                    PushToast(s.DockToOneNote ? "✓ 设置已保存并立即贴靠到 OneNote" : "✓ 设置已保存（已关闭自动贴靠，保持当前窗口形态）");
            }
            catch (Exception ex)
            {
                LogSettingsSave("SaveSettingsFromWeb post-save ERROR: " + ex.Message);
                PushToast("保存失败：" + ex.Message);
            }
        }

        private void TestConnectionAsync(string baseUrl, string apiKey, string model)
        {
            Task.Run(delegate
            {
                TestResult tr;
                try { tr = _ctx.Client.TestConnection(baseUrl, apiKey, model); }
                catch (Exception ex) { tr = new TestResult { Ok = false, Message = ex.Message }; }
                PostToWeb(new Dictionary<string, object>
                {
                    { "type", "testConnResult" },
                    { "ok", tr.Ok },
                    { "message", tr.Message }
                });
            });
        }

        private void OpenNotesFolder()
        {
            string dir = _ctx.Settings.OneNoteDataDir;
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
            {
                PushToast("本地缓存目录尚未创建，请先点一次「一键增量同步」");
                return;
            }
            try { Process.Start("explorer.exe", "\"" + dir + "\""); }
            catch (Exception ex) { PushToast("打开文件夹失败：" + ex.Message); }
        }

        private void ChooseNotesFolder()
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择笔记缓存文件夹";
                if (dlg.ShowDialog(_host) == DialogResult.OK)
                {
                    _ctx.Settings.OneNoteDataDir = dlg.SelectedPath;
                    PushSettings();
                }
            }
        }

        private void CheckAddinHealthAsync(bool showToast)
        {
            Task.Run(delegate
            {
                try
                {
                    AddinHealthReport rep = OneNoteAddinHealth.Check();
                    PostToWeb(new Dictionary<string, object>
                    {
                        { "type", "addinHealth" },
                        { "ok", rep.Ok },
                        { "summary", rep.Summary }
                    });
                    if (showToast) PushToast(rep.Ok ? "✓ 运行环境与加载项状态正常" : rep.Summary);
                }
                catch (Exception ex) { if (showToast) PushToast("自检失败：" + ex.Message); }
            });
        }

        private void RunOneClickDiagnosticsAsync()
        {
            Task.Run(delegate
            {
                try
                {
                    AddinHealthReport rep = OneNoteAddinHealth.Check();
                    string report = DiagnosticsExporter.BuildOneClickReport(
                        _ctx.Settings, _ctx.Engine, Theme.AppVersion, Theme.EditionLabel);
                    PostToWeb(new Dictionary<string, object>
                    {
                        { "type", "addinHealth" },
                        { "ok", rep.Ok },
                        { "summary", rep.Summary }
                    });
                    PostToWeb(new Dictionary<string, object>
                    {
                        { "type", "diagnosticsReport" },
                        { "text", report },
                        { "ok", rep.Ok },
                        { "summary", rep.Summary }
                    });
                }
                catch (Exception ex)
                {
                    PushToast("生成诊断信息失败：" + ex.Message);
                    PostToWeb(new Dictionary<string, object>
                    {
                        { "type", "diagnosticsReport" },
                        { "text", "" },
                        { "ok", false },
                        { "summary", "生成诊断信息失败：" + ex.Message }
                    });
                }
            });
        }

        private void RepairAddinHealthAsync()
        {
            PushToast("正在检查并修复 OneNote 加载项配置…");
            Task.Run(delegate
            {
                string msg;
                OneNoteAddinHealth.TryRepair(out msg);
                PushToast(msg);
                CheckAddinHealthAsync(false);
            });
        }

        private void ExportDiagnosticsFromUi()
        {
            try
            {
                using (SaveFileDialog dlg = new SaveFileDialog())
                {
                    dlg.Title = "导出 NoteRAG 脱敏诊断包";
                    dlg.Filter = "ZIP 压缩包 (*.zip)|*.zip";
                    dlg.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                    dlg.FileName = "NoteRAG-Diagnostics-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".zip";
                    if (dlg.ShowDialog(_host) != DialogResult.OK || string.IsNullOrEmpty(dlg.FileName)) return;

                    string zipPath = DiagnosticsExporter.ExportZip(_ctx.Settings, dlg.FileName);
                    PushToast("✓ 脱敏诊断包已导出（API Key 与笔记原文已自动剔除）");
                    try { Process.Start("explorer.exe", "/select,\"" + zipPath + "\""); } catch { }
                }
            }
            catch (Exception ex) { PushToast("导出诊断包失败：" + ex.Message); }
        }

        private void CheckForUpdateAsync(bool silent)
        {
            if (_updateChecking || _updateDownloading) return;
            _updateChecking = true;
            if (!silent)
            {
                PushUpdateState("checking", "正在连接 GitHub 检查最新版本…", false, "", "", 0, false);
            }
            Task.Run(delegate
            {
                try
                {
                    bool preferLite = UpdateService.CanUseLiteUpdate(_ctx.Settings);
                    GitHubReleaseInfo info = UpdateService.CheckLatestRelease(Theme.AppVersion, Theme.ReleaseRepo, preferLite);
                    _latestRelease = info;
                    if (info.Available)
                    {
                        string pkgTag = info.IsLitePackage ? "（轻量增量更新，无需重下模型）" : "（完整安装包）";
                        string msg = "发现新版本 v" + info.LatestVersion + "（当前 v" + info.CurrentVersion + "）" + pkgTag;
                        string notesMd = UpdateService.ExtractChangelogMarkdown(info.Notes);
                        bool canDownload = !string.IsNullOrEmpty(info.DownloadUrl) && !string.IsNullOrEmpty(info.Sha256AssetUrl);
                        if (!string.IsNullOrEmpty(info.DownloadUrl) && string.IsNullOrEmpty(info.Sha256AssetUrl))
                            msg += "（缺少 SHA-256 校验文件，请点击右侧 Release 页面手动核对下载）";
                        PushUpdateState("available", msg, canDownload,
                            info.ReleaseUrl, info.AssetName, 0, false, notesMd);
                        if (!silent)
                        {
                            PushToast("发现新版本 v" + info.LatestVersion + (info.IsLitePackage ? "（已匹配轻量更新包）" : ""));
                        }
                        else if (!string.Equals(_notifiedUpdateVersion, info.LatestVersion, StringComparison.OrdinalIgnoreCase))
                        {
                            _notifiedUpdateVersion = info.LatestVersion;
                            if (_host != null && !_host.IsDisposed)
                            {
                                string tipBody = info.IsLitePackage
                                    ? "已匹配轻量增量包（无需重下内置模型），点击前往「设置」一键升级。"
                                    : "点击前往「设置 → 软件版本与在线更新」一键升级至 v" + info.LatestVersion + "。";
                                _host.ShowTrayBalloon(
                                    "发现 NoteRAG 新版本 v" + info.LatestVersion,
                                    tipBody,
                                    ToolTipIcon.Info,
                                    delegate { _host.ActivatePanel("settings"); });
                            }
                        }
                    }
                    else
                    {
                        string latestMsg = "当前已是最新版本 v" + info.CurrentVersion + "（" + Theme.EditionLabel + "）";
                        PushUpdateState("latest", latestMsg, false, info.ReleaseUrl, "", 0, false);
                        if (!silent) PushToast("✓ 当前已是最新版本 v" + info.CurrentVersion);
                    }
                }
                catch (Exception ex)
                {
                    if (!silent)
                    {
                        string errMsg = ex.Message;
                        PushUpdateState("error", errMsg, false, "https://github.com/" + Theme.ReleaseRepo + "/releases", "", 0, false);
                        PushToast(errMsg);
                    }
                }
                finally { _updateChecking = false; }
            });
        }

        private void DownloadAndLaunchUpdateAsync()
        {
            if (_updateDownloading) return;
            GitHubReleaseInfo info = _latestRelease;
            if (info == null || string.IsNullOrEmpty(info.DownloadUrl))
            {
                PushToast("请先点击「检查更新」获取最新版本下载地址");
                return;
            }
            _updateDownloading = true;
            PushUpdateState("downloading", "正在准备下载新版本安装包…", false, info.ReleaseUrl, info.AssetName, 2, true);
            Task.Run(delegate
            {
                try
                {
                    string path = UpdateService.DownloadInstaller(
                        info.DownloadUrl,
                        info.AssetName,
                        info.Sha256AssetUrl,
                        delegate(int pct, string status)
                        {
                            PushUpdateState("downloading", status, false, info.ReleaseUrl, info.AssetName, pct, true);
                        },
                        CancellationToken.None);

                    PushUpdateState("downloaded", "安装包已就绪，正在启动安装向导…", false, info.ReleaseUrl, info.AssetName, 100, false);
                    if (_host != null && !_host.IsDisposed) _host.SetClosingForUpdate(true);
                    UpdateService.LaunchInstallerDetached(path);
                    PushToast("✓ 安装包已启动，正在关闭当前窗口以完成升级…");
                    Thread.Sleep(800);
                    if (_host != null && !_host.IsDisposed && _host.IsHandleCreated)
                    {
                        try { _host.BeginInvoke((Action)delegate { try { _host.Close(); } catch { } }); } catch { }
                    }
                }
                catch (Exception ex)
                {
                    PushUpdateState("error", "更新失败：" + ex.Message, true, info.ReleaseUrl, info.AssetName, 0, false);
                    PushToast("更新失败：" + ex.Message);
                }
                finally { _updateDownloading = false; }
            });
        }

        private void PushUpdateState(string status, string message, bool canDownload, string releaseUrl, string assetName, int progress, bool showProgress)
        {
            PushUpdateState(status, message, canDownload, releaseUrl, assetName, progress, showProgress, "");
        }

        private void PushUpdateState(string status, string message, bool canDownload, string releaseUrl, string assetName, int progress, bool showProgress, string notesMarkdown)
        {
            PostToWeb(new Dictionary<string, object>
            {
                { "type", "updateState" },
                { "status", status ?? "" },
                { "message", message ?? "" },
                { "notes", notesMarkdown ?? "" },
                { "canDownload", canDownload },
                { "releaseUrl", releaseUrl ?? "" },
                { "assetName", assetName ?? "" },
                { "progress", progress },
                { "showProgress", showProgress }
            });
        }

        private void OpenLicensesFolder()
        {
            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string[] candidates = new string[]
                {
                    Path.GetFullPath(Path.Combine(baseDir, "..\\..\\licenses")),
                    Path.GetFullPath(Path.Combine(baseDir, "..\\licenses")),
                    Path.GetFullPath(Path.Combine(baseDir, "licenses"))
                };
                for (int i = 0; i < candidates.Length; i++)
                {
                    if (Directory.Exists(candidates[i]))
                    {
                        Process.Start("explorer.exe", "\"" + candidates[i] + "\"");
                        return;
                    }
                }
                PushToast("隐私声明：笔记与向量默认保存在本机，仅在您配置云端模型时发送当前提问内容。");
            }
            catch (Exception ex) { PushToast("无法打开许可目录：" + ex.Message); }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (_pageSenseTimer != null) { _pageSenseTimer.Stop(); _pageSenseTimer.Dispose(); }
            if (_streamFlushTimer != null) { _streamFlushTimer.Stop(); _streamFlushTimer.Dispose(); }
            if (_chatCts != null) { try { _chatCts.Cancel(); } catch { } }
            if (_indexCts != null) { try { _indexCts.Cancel(); } catch { } }
            if (_webView != null) { try { _webView.Dispose(); } catch { } _webView = null; }
        }
    }
}
