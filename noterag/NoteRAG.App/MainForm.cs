using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using NoteRAG.App.Pages;
using NoteRAG.App.Ui;
using AppContext = NoteRAG.App.Pages.AppContext;

namespace NoteRAG.App
{
    /// <summary>
    /// 主壳：自定义标题栏（品牌 + 引擎徽标 + 窗口按钮）+ 左导航 + 页面宿主 + Toast 层。
    /// </summary>
    public class MainForm : Form
    {
        [DllImport("user32.dll")] private static extern bool ReleaseCapture();
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int Msg, IntPtr wParam, IntPtr lParam);

        // 让无边框窗口也带系统投影（v0.5.6）。
        // 无边框 + 圆角 Region 的窗口，Windows 默认既不画边线也不投阴影，于是跟别的窗口糊在一起分不清边界。
        // 这里把 CS_DROPSHADOW 加进窗口类样式；若系统/主题不支持，最坏也只是没有投影，不影响任何功能。
        private const int CS_DROPSHADOW = 0x00020000;

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
                return cp;
            }
        }

        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;
        // ---- 外壳尺寸（设计像素，一律经 Theme.S() 换算成当前 DPI 下的物理像素）----
        private static int TitleH { get { return Theme.S(38); } }
        private static int NavW { get { return Theme.S(156); } }
        private static int LogoSize { get { return Theme.S(18); } }
        private const string LogoResource = "NoteRAG.Assets.titlebar22.png";

        private AppContext _ctx;
        private string _initialPage;
        private uint _activateMsg;
        private bool _migrated;
        private bool _settingsLoadFailed;

        private Panel _titleBar;
        private Panel _body;
        private Panel _nav;
        private Panel _compactNav;
        private Label[] _compactBtns;
        private Panel _contentHost;
        private StatusPill _pill;
        private Toast _toast;
        private Label _btnDock, _btnExpand, _btnMin, _btnMax, _btnClose;
        private Label _navFoot;
        private Image _logo;
        private ShadowLayer _shadow;
        private ToolTip _tips;

        private NavItem[] _navItems;
        private ChatPage _chatPage;
        private KnowledgePage _kbPage;
        private SettingsPage _settingsPage;
        private AboutPage _aboutPage;

        private Timer _engineTimer;
        private Timer _dockTimer;
        private OneNoteHotkeyService _hotkeys;
        private WebSidebarController _webSidebar;
        private PanelDisplayMode _displayMode = PanelDisplayMode.DockedSidebar;
        private bool _autoExpanded;
        private Rectangle _lastOneNoteBounds;
        private bool _lastOneNoteMaximized;
        private bool _minimizedWithOneNote;
        private OneNoteDockTracker.SavedOneNoteLayout _savedOneNoteLayout;
        private DateTime _lastMakeRoomUtc = DateTime.MinValue;
        private Rectangle _lastMakeRoomSourceBounds;
        private bool _lastMakeRoomSourceMax;
        private bool _autoReserveToastShown;
        private string _currentPage = "chat";
        private bool _polling;
        private bool _engineUp;
        private bool _engineKnown;
        private bool _uiReady;
        // 本次进程内是否已经尝试过"自动启动引擎"。只试一次：
        // 失败就让用户去「知识库」页手动点（那里有完整的失败原因与重试），避免反复拉起。
        private bool _autoStartTried;
        private bool _legacyPasswordRotateAttempted;
        private bool _firstRunIndexingActive;
        private bool _closingForUpdate;
        private bool _closingBecauseOneNoteExited;
        private NotifyIcon _trayIcon;
        private Action _trayClickAction;

        public void SetClosingForUpdate(bool value) { _closingForUpdate = value; }

        public MainForm(string initialPage)
        {
            _initialPage = string.IsNullOrEmpty(initialPage) ? "chat" : initialPage;

            BuildContext();
            BuildUi();

            _activateMsg = Native.EnsureActivateMessage();

            Load += OnLoaded;
            Shown += delegate { TryPromoteWindow(); };
            FormClosing += OnFormClosing;
        }

        public AppContext Ctx { get { return _ctx; } }
        public bool EngineUp { get { return _engineUp; } }
        /// <summary>引擎正在启动（已拉起进程、还没通过健康检查）。界面据此显示"稍等"而不是"没开启"。</summary>
        public bool EngineStarting { get { return _pill != null && _pill.State == EngineState.Starting; } }
        public string CurrentPage { get { return _currentPage; } }
        public int EnginePort() { return _ctx.Engine.ActualPort(); }
        public bool IsDockedMode { get { return _displayMode != PanelDisplayMode.Floating; } }
        public bool IsExpandedMode { get { return _displayMode == PanelDisplayMode.ExpandedWide; } }

        private DockSide _dockSide = DockSide.Right;
        private bool _detachedByDrag;

        public void BeginDragWindow()
        {
            if (_displayMode != PanelDisplayMode.Floating)
            {
                _displayMode = PanelDisplayMode.Floating;
                _detachedByDrag = true;
                _autoExpanded = false;
                TopMost = false;
                if (IsHandleCreated)
                    OneNoteDockTracker.SetOwner(Handle, IntPtr.Zero);
                OneNoteDockTracker.RestoreOneNoteLayout(ref _savedOneNoteLayout);
                Padding = (_webSidebar != null && _webSidebar.IsActive) ? new Padding(Theme.S(3)) : new Padding(Theme.S(2));
                BackColor = Theme.Edge;
                UpdateModeButtons();
                if (_webSidebar != null && _webSidebar.IsActive)
                    _webSidebar.PushWindowMode(false, Width >= Theme.S(680));
            }
            ReleaseCapture();
            SendMessage(Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);

            // ★ 磁吸贴靠：拖拽松手后，若开启了自动贴靠且靠近 OneNote 左/右边缘（≤56px），自动磁吸贴合
            TryMagneticSnapAfterDrag();
        }

        private void TryMagneticSnapAfterDrag()
        {
            if (_ctx == null || _ctx.Settings == null || !_ctx.Settings.DockToOneNote) return;
            if (_displayMode != PanelDisplayMode.Floating) return;
            OneNoteDockTracker.OneNoteWindowState on = OneNoteDockTracker.QueryOneNoteWindow();
            if (!on.Found || on.Minimized) return;

            DockSide side;
            if (OneNoteDockTracker.TryDetectMagneticSnap(Bounds, on.VisibleBounds, Theme.S(56), out side))
            {
                _dockSide = side;
                _detachedByDrag = false;
                ApplyDisplayMode(PanelDisplayMode.DockedSidebar, false);
                ShowToast(side == DockSide.Left ? "🧲 已磁吸贴靠到 OneNote 左侧" : "🧲 已磁吸贴靠到 OneNote 右侧");
            }
        }

        public void ToggleDockMode()
        {
            bool nextDock = (_displayMode == PanelDisplayMode.Floating);
            if (_ctx != null && _ctx.Settings != null)
            {
                _ctx.Settings.DockToOneNote = nextDock;
                _ctx.Settings.UiModeInitialized = true;
                try { _ctx.Store.Save(_ctx.Settings); } catch { }
            }
            ApplyDisplayMode(nextDock ? PanelDisplayMode.DockedSidebar : PanelDisplayMode.Floating, true);
            if (_webSidebar != null && _webSidebar.IsActive)
                _webSidebar.PushSettings();
        }

        public void ToggleExpandMode()
        {
            _autoExpanded = false;
            if (_displayMode == PanelDisplayMode.Floating)
            {
                // 独立浮动模式下仅切换窗口宽度（420 <-> 860），绝不强制重新吸附 OneNote
                Screen scr = Screen.FromControl(this);
                Rectangle wa = scr != null ? scr.WorkingArea : Screen.PrimaryScreen.WorkingArea;
                bool currentlyWide = Width >= Theme.S(680);
                int newW = currentlyWide ? Theme.S(420) : Math.Min(Theme.S(860), wa.Width - 40);
                int newX = Math.Max(wa.Left, Math.Min(Left, wa.Right - newW));
                Bounds = new Rectangle(newX, Top, newW, Height);
                ApplyRegion();
                LayoutTitleBar();
                if (_webSidebar != null && _webSidebar.IsActive)
                    _webSidebar.PushWindowMode(false, !currentlyWide);
                ShowToast(currentlyWide ? "已恢复紧凑侧边栏宽度" : "已展开为宽窗口工作台");
                return;
            }
            if (_displayMode == PanelDisplayMode.ExpandedWide)
                ApplyDisplayMode(PanelDisplayMode.DockedSidebar, true);
            else
                ApplyDisplayMode(PanelDisplayMode.ExpandedWide, true);
        }

        public void FallbackToClassicUi()
        {
            if (InvokeRequired)
            {
                try { BeginInvoke((Action)FallbackToClassicUi); } catch { }
                return;
            }
            if (_webSidebar != null) { _webSidebar.Dispose(); _webSidebar = null; }
            if (_titleBar != null) _titleBar.Visible = true;
            if (_body != null) _body.Visible = true;
        }

        // Window activation is best-effort. A missing/blocked Win32 entry point must not
        // escape a WinForms event and trigger the .NET unhandled-exception dialog.
        private void TryPromoteWindow()
        {
            try { Native.PromoteWindow(Handle); }
            catch (EntryPointNotFoundException ex) { System.Diagnostics.Debug.WriteLine("Window activation API unavailable: " + ex.Message); }
            catch (DllNotFoundException ex) { System.Diagnostics.Debug.WriteLine("Window activation library unavailable: " + ex.Message); }
        }

        private void BuildContext()
        {
            _ctx = new AppContext();
            _ctx.Store = new SettingsStore();
            _ctx.Settings = _ctx.Store.Load();
            _settingsLoadFailed = _ctx.Store.LastLoadFailed;

            // 首次运行时生成引擎密钥（JWT_SECRET / SYSTEM_AES_KEY）及随机强口令并立即落盘，
            // 保证密钥跨重启稳定，同时避免配置损坏回落时重新生成可预测口令。
            if (_ctx.Settings.EnsureSecrets(!_settingsLoadFailed))
            {
                try { _ctx.Store.Save(_ctx.Settings); } catch { }
            }
            _ctx.State = new StateStore();
            _ctx.State.Load();

            if (string.IsNullOrEmpty(_ctx.State.KnowledgeBaseId) &&
                LocalEmbeddingSetup.AdoptBundledIfLegacyQwenMissing(_ctx.Settings))
            {
                try { _ctx.Store.Save(_ctx.Settings); } catch { }
            }

            if (_ctx.Store.MigratedOnLoad && !_ctx.State.SecretsDpapiMigrated)
            {
                _ctx.State.SecretsDpapiMigrated = true;
                _ctx.State.Save();
            }

            KnowledgeStats.LogDiagnostic("Startup migratedOnLoad=" + _ctx.Store.MigratedOnLoad +
                " secretsMigrated=" + _ctx.State.SecretsDpapiMigrated +
                " pwdRotated=" + _ctx.State.LegacyAdminPasswordRotated +
                " stateKbId=" + (_ctx.State.KnowledgeBaseId ?? "") +
                " embModel=" + (_ctx.Settings.EmbeddingModel ?? ""));

            if (!_settingsLoadFailed &&
                SettingsStore.IsLegacyDefaultPassword(_ctx.Settings.AdminPassword) &&
                !_ctx.State.LegacyAdminPasswordRotated &&
                !HasExistingEngineDb(_ctx.Settings))
            {
                string kbBefore = _ctx.State.KnowledgeBaseId ?? "";
                string rotNotice;
                bool rotatedOffline = _ctx.Store.TryRotateLegacyAdminPassword(_ctx.Settings, _ctx.State.LegacyAdminPasswordRotated, null, out rotNotice);
                KnowledgeStats.LogDiagnostic("RotateLegacyOffline rotated=" + rotatedOffline +
                    " kbBefore=" + kbBefore + " kbAfter=" + (_ctx.State.KnowledgeBaseId ?? ""));
                if (rotatedOffline)
                {
                    _ctx.State.SecretsDpapiMigrated = true;
                    _ctx.State.LegacyAdminPasswordRotated = true;
                    _ctx.State.Save();
                }
            }

            // 一次性迁移（BUG-01 / Q-07）
            _migrated = PathResolver.MigrateOnce(_ctx.Settings, _ctx.State);
            if (_migrated)
            {
                try { _ctx.Store.Save(_ctx.Settings); } catch { }
            }

            _ctx.Engine = new EngineManager(_ctx.Settings);
            _ctx.Client = new WeknoraClient(_ctx.Settings);
            _ctx.Ingest = new IngestService(_ctx.Settings, _ctx.Client, _ctx.State);
            _ctx.Stats = new KnowledgeStats(_ctx.State);
            _ctx.Sources = new SourceResolver(_ctx.Settings.OneNoteDataDir);
            _ctx.Host = this;
            _ctx.Navigator = new OneNoteSourceNavigator(this);
        }

        private void BuildUi()
        {
            Text = "NoteRAG";
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ClientSize = Theme.Sz(420, 680);
            MinimumSize = Theme.Sz(360, 480);
            Padding = new Padding(Theme.S(2));
            BackColor = Theme.Edge;
            Font = Theme.FontBody;
            DoubleBuffered = true;

            _tips = new ToolTip();
            _logo = LoadLogo();

            // ---- 标题栏 ----
            _titleBar = new Panel();
            _titleBar.Dock = DockStyle.Top;
            _titleBar.Height = TitleH;
            _titleBar.BackColor = Theme.Surface;
            _titleBar.Paint += OnTitlePaint;
            _titleBar.MouseDown += delegate(object s, MouseEventArgs e)
            {
                if (e.Button == MouseButtons.Left)
                {
                    // 手动拖拽时自动解除吸附，避免与用户抢窗口位置
                    if (_displayMode != PanelDisplayMode.Floating)
                    {
                        _displayMode = PanelDisplayMode.Floating;
                        _autoExpanded = false;
                        TopMost = false;
                        UpdateModeButtons();
                    }
                    ReleaseCapture();
                    SendMessage(Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
                }
            };
            _titleBar.Resize += delegate { LayoutTitleBar(); };

            _pill = new StatusPill();
            _pill.State = EngineState.Down;
            _pill.Click += delegate { NavTo("kb"); };
            _titleBar.Controls.Add(_pill);

            _btnDock = MakeWinButton("\u22A1");
            _btnDock.Click += delegate
            {
                if (_displayMode == PanelDisplayMode.Floating)
                    ApplyDisplayMode(PanelDisplayMode.DockedSidebar, true);
                else
                    ApplyDisplayMode(PanelDisplayMode.Floating, true);
            };
            _tips.SetToolTip(_btnDock, "吸附到 OneNote 右侧 / 切换为自由窗口");

            _btnExpand = MakeWinButton("\u2194");
            _btnExpand.Click += delegate
            {
                _autoExpanded = false;
                if (_displayMode == PanelDisplayMode.ExpandedWide)
                    ApplyDisplayMode(PanelDisplayMode.DockedSidebar, true);
                else
                    ApplyDisplayMode(PanelDisplayMode.ExpandedWide, true);
            };
            _tips.SetToolTip(_btnExpand, "展开宽窗口 / 收起为右侧侧边栏");

            _btnClose = MakeWinButton("\u2715");
            _btnClose.Click += delegate { Close(); };
            _btnMax = MakeWinButton("\u25A1");
            _btnMax.Click += delegate
            {
                WindowState = (WindowState == FormWindowState.Maximized) ? FormWindowState.Normal : FormWindowState.Maximized;
            };
            _btnMin = MakeWinButton("\u2014");
            _btnMin.Click += delegate { WindowState = FormWindowState.Minimized; };
            _titleBar.Controls.Add(_btnDock);
            _titleBar.Controls.Add(_btnExpand);
            _titleBar.Controls.Add(_btnClose);
            _titleBar.Controls.Add(_btnMax);
            _titleBar.Controls.Add(_btnMin);

            // ---- 主体 ----
            _contentHost = new Panel();
            _contentHost.Dock = DockStyle.Fill;
            _contentHost.BackColor = Theme.Surface;

            // 侧边栏紧凑顶部导航（Fluent 下划线风格，替代厚重纯紫块）
            _compactNav = new Panel();
            _compactNav.Dock = DockStyle.Top;
            _compactNav.Height = Theme.S(34);
            _compactNav.BackColor = Theme.Surface;
            _compactNav.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(Theme.Line, Theme.LineW))
                    e.Graphics.DrawLine(p, 0, _compactNav.ClientSize.Height - 1, _compactNav.ClientSize.Width, _compactNav.ClientSize.Height - 1);
                if (_compactBtns != null)
                {
                    for (int i = 0; i < _compactBtns.Length; i++)
                    {
                        if (string.Equals(_compactBtns[i].Tag as string, _currentPage, StringComparison.Ordinal))
                        {
                            Rectangle b = _compactBtns[i].Bounds;
                            int barW = Math.Max(Theme.S(24), b.Width - Theme.S(18));
                            int barX = b.Left + (b.Width - barW) / 2;
                            using (SolidBrush br = new SolidBrush(Theme.Primary))
                                e.Graphics.FillRectangle(br, barX, _compactNav.ClientSize.Height - Theme.S(3), barW, Theme.S(3));
                            break;
                        }
                    }
                }
            };
            _compactNav.Resize += delegate { LayoutCompactNav(); };

            string[] compactKeys = new string[] { "chat", "kb", "settings", "about" };
            string[] compactTexts = new string[] { "对话", "知识库", "设置", "关于" };
            _compactBtns = new Label[compactKeys.Length];
            for (int i = 0; i < compactKeys.Length; i++)
            {
                string key = compactKeys[i];
                Label tab = new Label();
                tab.Tag = key;
                tab.Text = compactTexts[i];
                tab.Font = Theme.FontSmall;
                tab.TextAlign = ContentAlignment.MiddleCenter;
                tab.AutoSize = false;
                tab.Cursor = Cursors.Hand;
                tab.Click += delegate { NavTo(key); };
                _compactNav.Controls.Add(tab);
                _compactBtns[i] = tab;
            }

            _nav = new Panel();
            _nav.Dock = DockStyle.Left;
            _nav.Width = NavW;
            _nav.BackColor = Theme.Bg;
            _nav.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(Theme.Line, Theme.LineW))
                    e.Graphics.DrawLine(p, _nav.ClientSize.Width - 1, 0, _nav.ClientSize.Width - 1, _nav.ClientSize.Height);
            };
            _nav.Resize += delegate { LayoutNav(); };

            _navItems = new NavItem[4];
            string[] keys = new string[] { "chat", "kb", "settings", "about" };
            string[] texts = new string[] { "对话", "知识库", "设置", "关于" };
            for (int i = 0; i < _navItems.Length; i++)
            {
                string key = keys[i];
                NavItem ni = new NavItem();
                ni.PageKey = key;
                ni.Text = texts[i];
                ni.Click += delegate { NavTo(key); };
                _nav.Controls.Add(ni);
                _navItems[i] = ni;
            }

            _navFoot = new Label();
            _navFoot.Text = "v" + Theme.AppVersion + "\r\n" + Theme.EditionLabel;
            _navFoot.Font = Theme.FontSmall;
            _navFoot.ForeColor = Theme.Text3;
            _navFoot.AutoSize = false;
            _nav.Controls.Add(_navFoot);

            _body = new Panel();
            _body.Dock = DockStyle.Fill;
            _body.BackColor = Theme.Bg;
            _body.Controls.Add(_contentHost);
            _body.Controls.Add(_compactNav);
            _body.Controls.Add(_nav);

            // ---- 四页（实例常驻，Visible 切换）----
            _chatPage = new ChatPage(_ctx);
            _kbPage = new KnowledgePage(_ctx);
            _settingsPage = new SettingsPage(_ctx);
            _aboutPage = new AboutPage(_ctx);
            AddPage(_chatPage);
            AddPage(_kbPage);
            AddPage(_settingsPage);
            AddPage(_aboutPage);

            // ---- Toast 浮层 ----
            _toast = new Toast();

            Controls.Add(_body);
            Controls.Add(_titleBar);
            Controls.Add(_toast);

            _webSidebar = new WebSidebarController(this, _ctx);
            if (_webSidebar.TryAttach())
            {
                _titleBar.Visible = false;
                _body.Visible = false;
                _toast.Visible = false;
                Padding = new Padding(0);
            }

            _uiReady = true;
            ApplyRegion();
            LayoutTitleBar();
            LayoutNav();
            NavTo(_initialPage);
        }

        private void AddPage(PageBase page)
        {
            page.Dock = DockStyle.Fill;
            page.Visible = false;
            _contentHost.Controls.Add(page);
        }

        /// <summary>
        /// 读标题栏用的品牌标记（随 exe 一起嵌入的 PNG）。
        /// 嵌在 exe 里而不是读外部文件：安装后只有一个自带资源，不依赖相对路径、
        /// 也不会因为用户挪动文件而消失。读不到就返回 null，标题栏会退回原来那个小圆点。
        /// </summary>
        private static Image LoadLogo()
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream s = asm.GetManifestResourceStream(LogoResource))
                {
                    if (s == null) return null;
                    using (Bitmap raw = new Bitmap(s))
                    {
                        // 复制一份，让返回的 Image 不再依赖那个流
                        return new Bitmap(raw);
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        private Label MakeWinButton(string glyph)
        {
            Label l = new Label();
            l.Text = glyph;
            l.Font = Theme.FontSecondary;
            l.ForeColor = Theme.Text3;
            l.TextAlign = ContentAlignment.MiddleCenter;
            l.AutoSize = false;
            l.Size = new Size(Theme.S(36), TitleH);
            l.Cursor = Cursors.Hand;
            l.MouseEnter += delegate { l.ForeColor = Theme.Text; };
            l.MouseLeave += delegate { l.ForeColor = Theme.Text3; };
            return l;
        }

        private void OnTitlePaint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int logoY = (TitleH - LogoSize) / 2;
            if (_logo != null)
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.DrawImage(_logo, new Rectangle(Theme.S(15), logoY, LogoSize, LogoSize));
            }
            else
            {
                // 兜底：资源读不到时退回 0.5.8 的小圆点，标题栏不至于开天窗
                using (SolidBrush b = new SolidBrush(Theme.Primary))
                    g.FillEllipse(b, Theme.S(16), TitleH / 2 - Theme.S(4), Theme.S(8), Theme.S(8));
            }
            TextRenderer.DrawText(g, "NoteRAG", Theme.FontTitle,
                new Point(Theme.S(15) + LogoSize + Theme.S(8), TitleH / 2 - Theme.S(11)), Theme.Text);
        }

        private void LayoutTitleBar()
        {
            int right = _titleBar.ClientSize.Width;
            bool isDockedSidebar = (_displayMode == PanelDisplayMode.DockedSidebar);
            bool narrow = isDockedSidebar || right < Theme.S(520);
            _btnClose.Location = new Point(right - Theme.S(36), 0);
            _btnMax.Visible = !narrow;
            _btnMin.Visible = !isDockedSidebar;
            int nextX = right - Theme.S(36);
            if (_btnMax.Visible)
            {
                nextX -= Theme.S(34);
                _btnMax.Location = new Point(nextX, 0);
            }
            if (_btnMin.Visible)
            {
                nextX -= Theme.S(34);
                _btnMin.Location = new Point(nextX, 0);
            }
            nextX -= Theme.S(34);
            _btnExpand.Location = new Point(nextX, 0);
            nextX -= Theme.S(34);
            _btnDock.Location = new Point(nextX, 0);

            int pillRight = nextX - Theme.S(8);
            int titleLeft = Theme.S(120);
            _pill.Visible = !isDockedSidebar && (pillRight - _pill.Width) > titleLeft;
            if (_pill.Visible)
                _pill.Location = new Point(pillRight - _pill.Width, (TitleH - _pill.Height) / 2);
        }

        private void LayoutCompactNav()
        {
            if (_compactNav == null || _compactBtns == null || _compactBtns.Length == 0) return;
            int pad = Theme.S(8);
            int gap = Theme.S(4);
            int avail = _compactNav.ClientSize.Width - pad * 2 - gap * (_compactBtns.Length - 1);
            int itemW = Math.Max(Theme.S(48), avail / _compactBtns.Length);
            int x = pad;
            for (int i = 0; i < _compactBtns.Length; i++)
            {
                _compactBtns[i].Bounds = new Rectangle(x, Theme.S(5), itemW, Theme.S(26));
                x += itemW + gap;
            }
        }

        private void UpdateModeButtons()
        {
            if (_btnDock == null || _btnExpand == null) return;
            bool docked = _displayMode != PanelDisplayMode.Floating;
            _btnDock.ForeColor = docked ? Theme.Primary : Theme.Text3;
            _btnExpand.Text = _displayMode == PanelDisplayMode.ExpandedWide ? "\u21E4" : "\u2194";
        }

        private bool _hasPositionedOnce;

        public void ApplyDisplayMode(PanelDisplayMode mode, bool showToast)
        {
            _displayMode = mode;
            bool isSidebar = (mode == PanelDisplayMode.DockedSidebar);
            bool isDocked = (mode != PanelDisplayMode.Floating);

            bool webUi = (_webSidebar != null && _webSidebar.IsActive);
            Padding = webUi
                ? (isDocked ? new Padding(0) : new Padding(Theme.S(3)))
                : (isDocked ? new Padding(1, 0, 0, 0) : new Padding(Theme.S(2)));
            BackColor = isDocked ? Theme.Line2 : Theme.Edge;
            if (_titleBar != null) _titleBar.BackColor = isSidebar ? Theme.Bg : Theme.Surface;
            if (_shadow != null) { _shadow.Suppressed = isDocked; _shadow.Update(); }

            if (!webUi)
            {
                if (_nav != null) _nav.Visible = !isSidebar;
                if (_compactNav != null) _compactNav.Visible = isSidebar;
                if (isSidebar) LayoutCompactNav();
            }

            OneNoteDockTracker.OneNoteWindowState on = OneNoteDockTracker.QueryOneNoteWindow();
            if (isDocked)
            {
                bool onUsable = on.Found && !on.Minimized && on.VisibleBounds.Left > -16000;
                int desiredW = isSidebar ? Theme.S(420) : Theme.S(960);
                // 即使 OneNote 处于最大化，也让 OneNote 自动铺满剩余工作区（左右两侧均支持），做到 0 遮挡无缝并排
                if (isSidebar && onUsable && !on.TrueFullscreen && ShouldReserveSpaceForOneNote())
                {
                    if (OneNoteDockTracker.TryMakeRoomNextToOneNote(on, desiredW, _dockSide, ref _savedOneNoteLayout))
                    {
                        on = OneNoteDockTracker.QueryOneNoteWindow();
                        onUsable = on.Found && !on.Minimized && on.VisibleBounds.Left > -16000;
                    }
                }
                else if (!ShouldReserveSpaceForOneNote())
                {
                    OneNoteDockTracker.RestoreOneNoteLayout(ref _savedOneNoteLayout);
                }
                _lastMakeRoomSourceBounds = Rectangle.Empty;
                _lastMakeRoomSourceMax = false;

                Rectangle target = OneNoteDockTracker.ComputeDockedBounds(
                    onUsable, on.VisibleBounds, on.Maximized, on.WorkArea, desiredW, _dockSide);
                WindowState = FormWindowState.Normal;
                Bounds = target;
                // 跨屏异构 DPI 场景下再通过原生 SetWindowPos 校准一次，防止 WinForms 跨屏缩放造成坐标漂移
                if (IsHandleCreated && Bounds != target)
                    OneNoteDockTracker.ApplyWindowBoundsNative(Handle, target);
                TopMost = false;
                if (IsHandleCreated)
                    OneNoteDockTracker.SetOwner(Handle, onUsable ? on.Handle : IntPtr.Zero);
                if (onUsable)
                {
                    _lastOneNoteBounds = on.VisibleBounds;
                    _lastOneNoteMaximized = on.Maximized;
                }
                _detachedByDrag = false;
                _hasPositionedOnce = true;
            }
            else
            {
                // ★ 关闭贴靠后严格保持当前窗口形态（宽高与位置不变），仅解除与 OneNote 的绑定与 Owner 关系
                TopMost = false;
                if (IsHandleCreated)
                    OneNoteDockTracker.SetOwner(Handle, IntPtr.Zero);
                OneNoteDockTracker.RestoreOneNoteLayout(ref _savedOneNoteLayout);
                if (!_hasPositionedOnce)
                {
                    Rectangle wa = on.WorkArea;
                    int fw = Math.Min(Theme.S(420), wa.Width - 40);
                    int fh = Math.Min(Theme.S(760), wa.Height - 40);
                    Bounds = new Rectangle(wa.Right - fw - Theme.S(16), wa.Top + (wa.Height - fh) / 2, fw, fh);
                    _hasPositionedOnce = true;
                }
            }

            UpdateModeButtons();
            if (_webSidebar != null && _webSidebar.IsActive)
                _webSidebar.PushWindowMode(isDocked, isDocked ? (mode == PanelDisplayMode.ExpandedWide) : (Width >= Theme.S(680)));
            ApplyRegion();
            LayoutTitleBar();
            if (showToast)
            {
                if (mode == PanelDisplayMode.DockedSidebar) ShowToast("已无缝贴合到 OneNote 右侧");
                else if (mode == PanelDisplayMode.ExpandedWide) ShowToast("已展开为宽窗口工作台");
                else ShowToast("已关闭自动贴靠，保持当前形态可自由拖拽");
            }
        }

        private bool _sawOneNoteRunning;
        private int _oneNoteMissingTicks;

        public void ApplyDockSettingNow(bool dockEnabled)
        {
            ApplyDockSettingNow(dockEnabled, true);
        }

        public void ApplyDockSettingNow(bool dockEnabled, bool showToast)
        {
            _lastOneNoteBounds = Rectangle.Empty;
            ApplyDisplayMode(dockEnabled ? PanelDisplayMode.DockedSidebar : PanelDisplayMode.Floating, showToast);
        }

        private bool ShouldReserveSpaceForOneNote()
        {
            return _ctx != null && _ctx.Settings != null && _ctx.Settings.ReserveSpaceWhenOneNoteMaximized;
        }

        private void OnDockTick()
        {
            // 随 OneNote 生命周期自动关闭：仅当用户开启 FollowOneNoteLifecycle 且曾检测到 OneNote 运行时生效
            bool onRunning = OneNoteComService.IsOneNoteRunning();
            if (onRunning)
            {
                _sawOneNoteRunning = true;
                _oneNoteMissingTicks = 0;
            }
            else if (_ctx != null && _ctx.Settings != null && _ctx.Settings.FollowOneNoteLifecycle && _sawOneNoteRunning)
            {
                _oneNoteMissingTicks++;
                if (_oneNoteMissingTicks >= 4)
                {
                    _sawOneNoteRunning = false;
                    _closingBecauseOneNoteExited = true;
                    try { Close(); } catch { }
                    return;
                }
            }

            if (!Visible) return;
            OneNoteDockTracker.OneNoteWindowState on = OneNoteDockTracker.QueryOneNoteWindow();

            // 磁吸自动重吸：若用户开启了自动贴靠，且当前处于临时拖拽悬浮状态，当用户把 OneNote 拖近 NoteRAG 松手后自动磁吸贴靠
            if (_displayMode == PanelDisplayMode.Floating)
            {
                if (_ctx != null && _ctx.Settings != null && _ctx.Settings.DockToOneNote &&
                    on.Found && !on.Minimized && !OneNoteDockTracker.IsLeftMouseButtonDown())
                {
                    bool oneNoteMoved = (_lastOneNoteBounds != Rectangle.Empty && on.VisibleBounds != _lastOneNoteBounds);
                    _lastOneNoteBounds = on.VisibleBounds;
                    _lastOneNoteMaximized = on.Maximized;
                    if (oneNoteMoved)
                    {
                        DockSide side;
                        if (OneNoteDockTracker.TryDetectMagneticSnap(Bounds, on.VisibleBounds, Theme.S(48), out side))
                        {
                            _dockSide = side;
                            _detachedByDrag = false;
                            ApplyDisplayMode(PanelDisplayMode.DockedSidebar, false);
                            ShowToast(side == DockSide.Left ? "🧲 已磁吸贴靠到 OneNote 左侧" : "🧲 已磁吸贴靠到 OneNote 右侧");
                        }
                    }
                }
                return;
            }

            if (!on.Found)
            {
                if (IsHandleCreated) OneNoteDockTracker.SetOwner(Handle, IntPtr.Zero);
                _minimizedWithOneNote = false;
                _lastMakeRoomSourceBounds = Rectangle.Empty;
                _lastMakeRoomSourceMax = false;
                OneNoteDockTracker.RestoreOneNoteLayout(ref _savedOneNoteLayout);
                return;
            }
            if (on.Minimized)
            {
                if (WindowState != FormWindowState.Minimized)
                {
                    _minimizedWithOneNote = true;
                    WindowState = FormWindowState.Minimized;
                }
                return;
            }
            if (_minimizedWithOneNote)
            {
                _minimizedWithOneNote = false;
                if (WindowState == FormWindowState.Minimized)
                    WindowState = FormWindowState.Normal;
            }
            if (WindowState == FormWindowState.Minimized)
                return;

            int desiredW = _displayMode == PanelDisplayMode.DockedSidebar ? Theme.S(420) : Theme.S(960);
            if (_displayMode == PanelDisplayMode.DockedSidebar && !on.TrueFullscreen &&
                ShouldReserveSpaceForOneNote() && !OneNoteDockTracker.IsLeftMouseButtonDown())
            {
                bool needsRoom;
                OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds(
                    on.WorkArea, on.VisibleBounds, on.Maximized, desiredW, _dockSide, out needsRoom);
                if (needsRoom)
                {
                    bool sameAsLast = (_lastMakeRoomSourceBounds == on.VisibleBounds && _lastMakeRoomSourceMax == on.Maximized);
                    bool cooldownElapsed = (DateTime.UtcNow - _lastMakeRoomUtc).TotalMilliseconds >= 350;
                    if (!sameAsLast && cooldownElapsed)
                    {
                        _lastMakeRoomUtc = DateTime.UtcNow;
                        _lastMakeRoomSourceBounds = on.VisibleBounds;
                        _lastMakeRoomSourceMax = on.Maximized;
                        if (OneNoteDockTracker.TryMakeRoomNextToOneNote(on, desiredW, _dockSide, ref _savedOneNoteLayout))
                        {
                            OneNoteDockTracker.OneNoteWindowState after = OneNoteDockTracker.QueryOneNoteWindow();
                            if (after.Found && !after.Minimized)
                                on = after;
                            if (!_autoReserveToastShown)
                            {
                                _autoReserveToastShown = true;
                                ShowToast("已为 OneNote 自动分屏预留侧边栏空间（可在设置中关闭）");
                            }
                        }
                    }
                }
            }
            // 始终校验 Bounds != target，无论 OneNote 在主屏还是异构 DPI 扩展屏拖动/缩放，都在 250ms 内自动 0px 贴靠
            Rectangle target = OneNoteDockTracker.ComputeDockedBounds(true, on.VisibleBounds, on.Maximized, on.WorkArea, desiredW, _dockSide);
            bool moved = (on.VisibleBounds != _lastOneNoteBounds || on.Maximized != _lastOneNoteMaximized);
            if (moved || Bounds != target)
            {
                _lastOneNoteBounds = on.VisibleBounds;
                _lastOneNoteMaximized = on.Maximized;
                if (Bounds != target)
                {
                    Bounds = target;
                    if (IsHandleCreated && Bounds != target)
                        OneNoteDockTracker.ApplyWindowBoundsNative(Handle, target);
                    ApplyRegion();
                }
                if (IsHandleCreated) OneNoteDockTracker.SetOwner(Handle, on.Handle);
            }
        }

        private void LayoutNav()
        {
            int y = Theme.S(12);
            for (int i = 0; i < _navItems.Length; i++)
            {
                _navItems[i].Bounds = new Rectangle(Theme.S(10), y, NavW - Theme.S(20), Theme.S(40));
                y += Theme.S(42);
            }
            // 0.5.36：两行文字在 9.5pt 下需要 44px，旧高度 36 会把第二行切掉一半。
            _navFoot.Bounds = new Rectangle(Theme.S(14), _nav.ClientSize.Height - Theme.S(52), NavW - Theme.S(28), Theme.S(44));
        }

        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        private static extern bool ChangeWindowMessageFilterEx(IntPtr hwnd, uint message, uint action, IntPtr pChangeFilterStruct);

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_activateMsg != 0)
            {
                try { ChangeWindowMessageFilterEx(Handle, _activateMsg, 1, IntPtr.Zero); } catch { }
            }
        }

        // ---- 激活消息 / 单实例唤起 / 浮动边缘缩放 ----
        protected override void WndProc(ref Message m)
        {
            if (_activateMsg != 0 && m.Msg == (int)_activateMsg)
            {
                int code = m.WParam.ToInt32();
                string rawPage = Program.PageFromCode(code);
                string consumed = OneNoteBridge.ConsumeNavigationRequest();
                string targetPage = (!string.IsNullOrEmpty(consumed) && (rawPage == "chat" || string.IsNullOrEmpty(rawPage)))
                    ? consumed : rawPage;
                OneNoteBridge.LogNavTrace("MainForm.WndProc activateMsg code=" + code +
                    " rawPage=" + rawPage + " consumed=" + (consumed ?? "") + " effectivePage=" + targetPage);
                ActivatePanel(targetPage);
            }
            // 自由浮动模式下支持四边/四角拖拽缩放窗口尺寸
            if (m.Msg == 0x0084 && _displayMode == PanelDisplayMode.Floating) // WM_NCHITTEST
            {
                base.WndProc(ref m);
                if (m.Result.ToInt32() == 1) // HTCLIENT
                {
                    int lParam = m.LParam.ToInt32();
                    Point pt = PointToClient(new Point((short)(lParam & 0xFFFF), (short)((lParam >> 16) & 0xFFFF)));
                    int grip = Theme.S(6);
                    bool left = pt.X <= grip;
                    bool right = pt.X >= ClientSize.Width - grip;
                    bool top = pt.Y <= grip;
                    bool bottom = pt.Y >= ClientSize.Height - grip;
                    if (top && left) m.Result = (IntPtr)13;       // HTTOPLEFT
                    else if (top && right) m.Result = (IntPtr)14; // HTTOPRIGHT
                    else if (bottom && left) m.Result = (IntPtr)16;  // HTBOTTOMLEFT
                    else if (bottom && right) m.Result = (IntPtr)17; // HTBOTTOMRIGHT
                    else if (left) m.Result = (IntPtr)10;         // HTLEFT
                    else if (right) m.Result = (IntPtr)11;        // HTRIGHT
                    else if (top) m.Result = (IntPtr)12;          // HTTOP
                    else if (bottom) m.Result = (IntPtr)15;       // HTBOTTOM
                }
                return;
            }
            if (m.Msg == 0x0232 && _displayMode == PanelDisplayMode.Floating) // WM_EXITSIZEMOVE
            {
                base.WndProc(ref m);
                TryMagneticSnapAfterDrag();
                return;
            }
            base.WndProc(ref m);
        }

        public void ActivatePanel(string page)
        {
            if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
            Show();
            Activate();
            BringToFront();
            TryPromoteWindow();
            // 从 OneNote 功能区点按钮唤起面板时，也顺手确认一下引擎（内部只试一次，重复调用无副作用）。
            // 这条路径原先被漏掉了：已经运行中的窗口走的是 RegisterWindowMessage 广播，
            // 不会重新执行 OnLoaded，不在这里补一次就会"面板开着、引擎却没起"。
            AutoStartEngineIfConfigured();
            if (page == "ai_task" && _webSidebar != null && _webSidebar.IsActive)
            {
                _webSidebar.SwitchTab("ai_task");
                return;
            }
            NavTo(page);
            if (page == "chat") ShowToast("已打开 NoteRAG 助手面板");
            else if (page == "settings") ShowToast("已打开设置");
            else if (page == "kb") StartIndex();
            else if (page == "commands") CommandPaletteDialog.Show(this);
        }

        public void PrefillChat(string text)
        {
            ActivatePanel("chat");
            _chatPage.PrefillQuestion(text);
        }

        public void PrefillClipboard()
        {
            try
            {
                string text = Clipboard.ContainsText() ? Clipboard.GetText() : "";
                if (String.IsNullOrWhiteSpace(text))
                {
                    NavTo("chat");
                    ShowToast("剪贴板没有文本；先在 OneNote 复制要分析的内容");
                    return;
                }
                if (text.Length > 12000) text = text.Substring(0, 12000) + "\r\n（内容过长，已截取前 12000 个字符）";
                PrefillChat("请分析以下我从 OneNote 复制的内容，概括重点并指出值得注意的事项：\r\n\r\n---\r\n" + text + "\r\n---\r\n");
            }
            catch (Exception ex) { ShowToast("读取剪贴板失败：" + ex.Message); }
        }

        public void AnalyzeCurrentOneNotePage()
        {
            ShowToast("正在读取当前 OneNote 页面…");
            Task.Run(delegate
            {
                OneNoteCurrentPage page = OneNoteComService.GetCurrentPage();
                try
                {
                    BeginInvoke((Action)delegate
                    {
                        if (!page.Ok)
                        {
                            ShowToast(string.IsNullOrEmpty(page.Error) ? "未能读取当前 OneNote 页面" : page.Error);
                            return;
                        }
                        string content = (page.Markdown ?? "").Trim();
                        if (content.Length == 0) { ShowToast("当前 OneNote 页面正文为空"); return; }
                        if (content.Length > 12000) content = content.Substring(0, 12000) + "\r\n（内容过长，已截取前 12000 个字符）";
                        string header = string.IsNullOrEmpty(page.Title) ? "当前 OneNote 页面" : ("《" + page.Title + "》");
                        PrefillChat("请分析我的 OneNote 页面" + header + "，先概括核心要点，再列出待办或需要关注的事项：\r\n\r\n---\r\n" + content + "\r\n---\r\n");
                        ShowToast("已载入当前页面：" + header);
                    });
                }
                catch { }
            });
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.Shift | Keys.P))
            {
                CommandPaletteDialog.Show(this);
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        public void OpenOneNoteAndDock()
        {
            Task.Run(delegate
            {
                try
                {
                    OneNoteDockTracker.OneNoteWindowState existing = OneNoteDockTracker.QueryOneNoteWindow();
                    bool activatedExisting = existing.Found && existing.Handle != IntPtr.Zero &&
                        OneNoteDockTracker.ActivateOneNoteWindow(existing.Handle, existing.Minimized);

                    if (OneNoteDockTracker.ShouldLaunchNewOneNoteProcess(activatedExisting))
                    {
                        System.Diagnostics.Process.Start("onenote.exe");
                    }

                    DateTime deadline = DateTime.UtcNow.AddSeconds(8);
                    while (DateTime.UtcNow < deadline)
                    {
                        OneNoteDockTracker.OneNoteWindowState on = OneNoteDockTracker.QueryOneNoteWindow();
                        if (on.Found && !on.Minimized) break;
                        System.Threading.Thread.Sleep(250);
                    }

                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((Action)delegate
                        {
                            if (IsDisposed) return;
                            if (_ctx != null && _ctx.Settings != null && _ctx.Settings.DockToOneNote)
                            {
                                ApplyDisplayMode(PanelDisplayMode.DockedSidebar, false);
                                ShowToast(activatedExisting ? "已定位到 OneNote 窗口并贴边对齐" : "已打开 OneNote 并自动贴边对齐");
                            }
                            else
                            {
                                ShowToast(activatedExisting ? "已切换到 OneNote 窗口" : "已打开 OneNote");
                            }
                        });
                    }
                }
                catch (Exception ex)
                {
                    if (!IsDisposed && IsHandleCreated)
                        try { BeginInvoke((Action)delegate { ShowToast("未能打开 OneNote：" + ex.Message); }); } catch { }
                }
            });
        }

        public void RefreshMarkdownHotkeys()
        {
            if (_hotkeys == null || _ctx == null || _ctx.Settings == null) return;
            // 若 OneNote 会话内的 Connect.dll 桥接在线，由 Connect.dll 原生托管局部热键，避免双进程抢键
            Task.Run(delegate
            {
                bool connectOwnsHotkeys = OneNoteBridge.IsBridgeAlive();
                if (!IsDisposed && IsHandleCreated)
                {
                    try
                    {
                        BeginInvoke((Action)delegate
                        {
                            if (_hotkeys != null && _ctx != null && _ctx.Settings != null)
                            {
                                _hotkeys.Configure(
                                    !connectOwnsHotkeys && _ctx.Settings.EnableMarkdownHotkeys,
                                    !connectOwnsHotkeys && _ctx.Settings.EnableLiveMarkdown);
                            }
                        });
                    }
                    catch { }
                }
            });
        }

        // ---- 导航 ----
        public void NavTo(string page)
        {
            if (page == "ai_task" && _webSidebar != null && _webSidebar.IsActive)
            {
                _webSidebar.SwitchTab("ai_task");
                return;
            }
            if (page != "chat" && page != "kb" && page != "settings" && page != "about") page = "chat";
            _currentPage = page;

            if (_webSidebar != null && _webSidebar.IsActive)
            {
                _webSidebar.SwitchTab(page);
                return;
            }

            _chatPage.Visible = page == "chat";
            _kbPage.Visible = page == "kb";
            _settingsPage.Visible = page == "settings";
            _aboutPage.Visible = page == "about";

            for (int i = 0; i < _navItems.Length; i++)
                _navItems[i].Selected = _navItems[i].PageKey == page;

            if (_compactBtns != null)
            {
                for (int i = 0; i < _compactBtns.Length; i++)
                {
                    bool active = string.Equals(_compactBtns[i].Tag as string, page, StringComparison.Ordinal);
                    _compactBtns[i].BackColor = Theme.Surface;
                    _compactBtns[i].ForeColor = active ? Theme.Primary : Theme.Text2;
                    _compactBtns[i].Font = active ? Theme.FontSmallBold : Theme.FontSmall;
                }
                if (_compactNav != null) _compactNav.Invalidate();
            }

            PageBase pb = null;
            if (page == "chat") pb = _chatPage;
            else if (page == "kb") pb = _kbPage;
            else if (page == "settings") pb = _settingsPage;
            else pb = _aboutPage;
            if (pb != null) pb.OnEnter();
        }

        // ---- Toast ----
        public void ShowToast(string msg)
        {
            if (string.IsNullOrEmpty(msg)) return;
            if (_webSidebar != null && _webSidebar.IsActive)
            {
                _webSidebar.PushToast(msg);
                return;
            }
            if (_toast == null) return;
            _toast.ShowToast(msg);
            PositionToast();
            _toast.BringToFront();
        }

        private void PositionToast()
        {
            if (_toast == null) return;
            int x = (ClientSize.Width - _toast.Width) / 2;
            int y = ClientSize.Height - _toast.Height - Theme.S(24);
            if (x < 0) x = 0;
            if (y < 0) y = 0;
            _toast.Location = new Point(x, y);
        }

        // ---- 一键索引入口（Ribbon / 对话页）----
        public void StartIndex()
        {
            if (_webSidebar != null && _webSidebar.IsActive)
            {
                _webSidebar.SwitchTab("kb");
                _webSidebar.StartIndexAsync(false);
                return;
            }
            NavTo("kb");
            _kbPage.StartIndex();
        }

        public void RefreshChatEmpty()
        {
            if (_chatPage != null) _chatPage.RefreshEmpty();
        }

        public void RefreshEngineState()
        {
            OnEngineTick();
        }

        // ---- 引擎状态轮询 ----
        private void OnLoaded(object sender, EventArgs e)
        {
            PanelDisplayMode initMode = _ctx.Settings.DockToOneNote
                ? PanelDisplayMode.DockedSidebar : PanelDisplayMode.Floating;
            ApplyDisplayMode(initMode, false);
            string pendingNav = OneNoteBridge.ConsumeNavigationRequest();
            if (!string.IsNullOrEmpty(pendingNav) && _initialPage == "chat")
            {
                _initialPage = pendingNav;
                OneNoteBridge.LogNavTrace("MainForm.OnLoaded applied pendingNav=" + pendingNav);
            }
            NavTo(_initialPage);

            if (_ctx.Settings.AutoOpenOneNote && !OneNoteComService.IsOneNoteRunning())
            {
                OpenOneNoteAndDock();
            }

            _dockTimer = new Timer();
            _dockTimer.Interval = 250;
            _dockTimer.Tick += delegate { OnDockTick(); };
            _dockTimer.Start();

            // 启动 OneNote 前台局部 Markdown 热键（Enter 实时转、Ctrl+Shift+V/M/C、Alt+/ 块菜单）
            _hotkeys = new OneNoteHotkeyService(
                delegate(string msg)
                {
                    if (!IsDisposed && IsHandleCreated)
                        try { BeginInvoke((Action)delegate { ShowToast(msg); }); } catch { }
                },
                delegate
                {
                    if (!IsDisposed && IsHandleCreated)
                        try
                        {
                            BeginInvoke((Action)delegate
                            {
                                SlashBlockPopup.ShowNearCursor(delegate(string msg)
                                {
                                    if (!IsDisposed && IsHandleCreated)
                                        try { BeginInvoke((Action)delegate { ShowToast(msg); }); } catch { }
                                });
                            });
                        }
                        catch { }
                });
            RefreshMarkdownHotkeys();

            // 窗口投影层：独立的一层窗口，挂在主窗口正下方。
            // 放在 Load 而不是构造函数里 —— 这时窗口已在屏幕上、位置尺寸都已确定，
            // 投影一次就能画对；放早了会先画一次再纠正，肉眼能看到闪。
            _shadow = new ShadowLayer(this);
            _shadow.Suppressed = (_displayMode != PanelDisplayMode.Floating);
            _shadow.Attach();

            if (_settingsLoadFailed) ShowToast("配置文件损坏无法恢复，请到「设置」页重新填写 API Key 与本地引擎口令");
            else if (_migrated) ShowToast("已自动修正引擎路径");
            else if (_initialPage == "settings") ShowToast("已打开设置");

            _engineTimer = new Timer();
            _engineTimer.Interval = 3000;
            _engineTimer.Tick += delegate { OnEngineTick(); };
            _engineTimer.Start();
            OnEngineTick();

            // 需求（v0.5.10）：模型服务已经配好时，启动程序就顺手把引擎拉起来，
            // 省掉用户每次都要去「知识库」页手点一下「启动引擎」。
            AutoStartEngineIfConfigured();

            // 若启用了本机向量模型且模型文件已在本地（内置 BGE 或已下载 Qwen3），
            // 在后台静默拉起本地向量服务，用户提问时无需再弹准备向导。
            if (_ctx.Settings.UseLocalEmbedding && LocalEmbeddingSetup.ModelDownloaded(_ctx.Settings))
            {
                Task.Run(delegate
                {
                    try
                    {
                        if (!LocalEmbeddingSetup.IsPrepared(_ctx.Settings))
                            LocalEmbeddingSetup.Prepare(_ctx.Settings, null, System.Threading.CancellationToken.None);
                    }
                    catch { }
                });
            }

            // ★ 0.5.35：不要用"本地 .md 文件数"当对话页的篇数。
            // 那个数字只说明"导出目录里有 78 个文件"，和"引擎里真能搜到 78 篇"是两件事：
            // 索引被静默丢弃、或库绑的是别的嵌入模型时，文件一个不少、检索却一条都打不中，
            // 首页却照样写着"78 篇已建好索引"——用户只会觉得 AI 在骗人。
            // 这里直接走知识库页的统计（只认引擎真实 parse_status），顺带把"—"也修掉。
            try { BeginInvoke((Action)delegate { if (_webSidebar != null && _webSidebar.IsActive) _webSidebar.RefreshStatsAsync(); else _kbPage.RefreshStats(); }); } catch { }

            if (_initialPage == "kb")
            {
                BeginInvoke((Action)delegate { StartIndex(); });
            }

            // 首装自动提示；旧版本升级用户若本机向量模型尚未就绪，也主动提示一次，
            // 不必等到点「发送」或「索引」时才被动触发。探测放后台，避免启动界面卡顿。
            if (_ctx.State.FirstRun)
            {
                _ctx.State.FirstRun = false;
                _ctx.State.LocalSetupGuideSeen = true;
                try { _ctx.State.Save(); } catch { }
                ScheduleFirstRunGuide();
            }
            else if (!_ctx.State.LocalSetupGuideSeen && _ctx.Settings.UseLocalEmbedding)
            {
                Task.Run(delegate
                {
                    bool needsGuide = !LocalEmbeddingSetup.IsSetupReadyForPrompt();
                    if (!needsGuide || IsDisposed || !IsHandleCreated) return;
                    try
                    {
                        BeginInvoke((Action)delegate
                        {
                            if (IsDisposed || _ctx.State.LocalSetupGuideSeen) return;
                            _ctx.State.LocalSetupGuideSeen = true;
                            try { _ctx.State.Save(); } catch { }
                            ShowFirstRunGuide();
                        });
                    }
                    catch { }
                });
            }
        }

        private void ScheduleFirstRunGuide()
        {
            Timer once = new Timer();
            once.Interval = 400;   // 让主窗口先画出来，弹窗居中才不会偏
            once.Tick += delegate
            {
                once.Stop();
                once.Dispose();
                ShowFirstRunGuide();
            };
            once.Start();
        }

        /// <summary>第一次装完之后的首次配置向导（内容见 Ui/SetupGuideDialog.cs）。</summary>
        private void ShowFirstRunGuide()
        {
            SetupGuideChoice choice = SetupGuideDialog.Show(this, _ctx.Settings, _ctx.Store);
            if (_webSidebar != null && _webSidebar.IsActive) _webSidebar.PushSettings();
            if (choice == SetupGuideChoice.Settings) NavTo("settings");
            else if (choice == SetupGuideChoice.SetupAndIndex) StartLocalEmbeddingSetupAndIndex();
            else ShowToast("随时可从「知识库」页开始索引，或到「设置」页配置模型");
        }

        private void EnsureTrayIcon()
        {
            if (_trayIcon != null) return;
            Icon appIcon = null;
            try { appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            if (appIcon == null) appIcon = SystemIcons.Application;
            _trayIcon = new NotifyIcon();
            _trayIcon.Icon = appIcon;
            _trayIcon.Text = "NoteRAG";
            _trayIcon.BalloonTipClicked += delegate { InvokeTrayAction(); };
            _trayIcon.Click += delegate { InvokeTrayAction(); };
        }

        private void InvokeTrayAction()
        {
            Action act = _trayClickAction;
            try
            {
                if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
                Show();
                Activate();
            }
            catch { }
            if (act != null)
            {
                try { act(); } catch { }
            }
        }

        public void ShowTrayBalloon(string title, string text, ToolTipIcon icon, Action onClick)
        {
            if (IsDisposed) return;
            Action show = delegate
            {
                try
                {
                    EnsureTrayIcon();
                    _trayClickAction = onClick;
                    _trayIcon.Visible = true;
                    _trayIcon.ShowBalloonTip(7000, string.IsNullOrEmpty(title) ? "NoteRAG" : title,
                        string.IsNullOrEmpty(text) ? "" : text, icon);
                }
                catch { }
            };
            if (InvokeRequired && IsHandleCreated)
            {
                try { BeginInvoke(show); } catch { }
            }
            else show();
        }

        public void StartLocalEmbeddingSetupAndIndex()
        {
            if (_firstRunIndexingActive)
            {
                ShowToast("首次本地索引正在后台进行，完成后会自动通知。");
                return;
            }

            string dir = _ctx.Settings.OneNoteDataDir;
            if (string.IsNullOrEmpty(dir))
            {
                dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "notes_cache");
                Directory.CreateDirectory(dir);
                _ctx.Settings.OneNoteDataDir = dir;
                _ctx.Store.Save(_ctx.Settings);
                _ctx.Sources = new SourceResolver(dir);
            }

            bool needDownload = !LocalEmbeddingSetup.ModelDownloaded(_ctx.Settings);
            string modelName = LocalEmbeddingSetup.EffectiveModelName(_ctx.Settings);
            if (needDownload)
            {
                string sizeHint = LocalEmbeddingSetup.IsQwenSelected(_ctx.Settings) ? "约 640 MB" : "约 105 MB";
                DialogResult confirm = MessageBox.Show(this,
                    "即将准备 " + modelName + " 向量模型（" + sizeHint + "），并自动从 OneNote 同步笔记建立索引。整个过程在后台执行，不影响 OneNote。继续吗？",
                    "准备向量模型并建立索引", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (confirm != DialogResult.Yes) return;
            }

            _ctx.Settings.UseLocalEmbedding = true;
            _ctx.Settings.EmbeddingModel = modelName;
            _ctx.Settings.EmbeddingDimension = LocalEmbeddingSetup.ExpectedDimension(_ctx.Settings);
            _ctx.Store.Save(_ctx.Settings);
            _ctx.Engine = new EngineManager(_ctx.Settings);
            _ctx.Client = new WeknoraClient(_ctx.Settings);
            _ctx.Ingest = new IngestService(_ctx.Settings, _ctx.Client, _ctx.State);
            _firstRunIndexingActive = true;

            LocalSetupProgressDialog.StartNonBlocking(this, delegate(LocalEmbeddingProgressHandler setupProgress,
                IngestProgressHandler indexProgress, System.Threading.CancellationToken cancel)
            {
                LocalEmbeddingSetup.Prepare(_ctx.Settings, setupProgress, cancel);
                cancel.ThrowIfCancellationRequested();
                if (_ctx.Settings.UseLocalEmbedding && _ctx.Engine.IsAlreadyUp())
                {
                    setupProgress(new LocalEmbeddingProgress { Stage = "engine-restart", Message = "正在重启本机引擎以启用向量模型…", Percent = -1, CanCancel = false });
                    _ctx.Engine.RestartForLocalEmbedding();
                    if (!_ctx.Engine.WaitHealthy(90))
                        throw new InvalidOperationException(string.IsNullOrEmpty(_ctx.Engine.LastStartError) ? "重启本机引擎失败。" : _ctx.Engine.LastStartError);
                }
                setupProgress(new LocalEmbeddingProgress { Stage = "engine", Message = "正在启动 NoteRAG 索引引擎…", Percent = -1, CanCancel = false });
                if (!_ctx.Engine.IsAlreadyUp())
                {
                    _ctx.Engine.Start();
                    if (!_ctx.Engine.WaitHealthy(90))
                        throw new InvalidOperationException(string.IsNullOrEmpty(_ctx.Engine.LastStartError) ? "NoteRAG 引擎启动超时。" : _ctx.Engine.LastStartError);
                }
                cancel.ThrowIfCancellationRequested();
                setupProgress(new LocalEmbeddingProgress { Stage = "export", Message = "正在从 OneNote 实时同步笔记…", Percent = -1, CanCancel = true });
                NoteExportService.Run(dir, delegate(string line)
                {
                    if (!string.IsNullOrWhiteSpace(line))
                        setupProgress(new LocalEmbeddingProgress { Stage = "export", Message = line.Trim(), Percent = -1, CanCancel = true });
                }, cancel);
                cancel.ThrowIfCancellationRequested();
                setupProgress(new LocalEmbeddingProgress { Stage = "index", Message = "正在连接本地索引并准备笔记…", Percent = 0, CanCancel = true });
                _ctx.Client.Login();
                string modelId = _ctx.Client.EnsureEmbeddingModel();
                string kbId = _ctx.Client.EnsureKnowledgeBase(_ctx.Settings.KnowledgeBaseName, modelId);
                IngestResult indexed = _ctx.Ingest.IngestDirectory(dir, kbId, indexProgress, cancel);
                if (indexed.Cancelled) return "索引已取消。";
                _ctx.State.LastIndexTime = DateTime.Now;
                _ctx.State.Save();
                return "索引完成：新增 " + indexed.Added + " 篇，更新 " + indexed.Updated + " 篇，跳过未变化 " + indexed.Skipped +
                    " 篇，失败 " + (indexed.Failures == null ? 0 : indexed.Failures.Count) + " 篇，共 " + indexed.Total + " 篇。";
            },
            delegate(string result, bool ok)
            {
                _firstRunIndexingActive = false;
                if (ok)
                {
                    ShowToast("首次本地索引已完成");
                    _kbPage.SetEngineUp(true);
                    _kbPage.RefreshStats();
                    if (_webSidebar != null && _webSidebar.IsActive)
                    {
                        _webSidebar.RefreshStatsAsync();
                    }
                }
                OnEngineTick();
            });
        }

        private static bool HasMarkdownNotes(string dir)
        {
            if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir)) return false;
            try
            {
                return Directory.GetFiles(dir, "*.md", SearchOption.AllDirectories).Length > 0 ||
                       Directory.GetFiles(dir, "*.markdown", SearchOption.AllDirectories).Length > 0;
            }
            catch { return false; }
        }

        /// <summary>
        /// 「API 已经配置」的判据：要么勾了本机 Ollama（不需要密钥），要么填了对话服务的访问密钥。
        /// 没配的时候**不**自动启动 —— 那时用户还没进入"能用"的状态，
        /// 应该由首次配置向导先引导他去填，而不是先把引擎拉起来。
        /// </summary>
        private bool IsModelConfigured()
        {
            AppSettings s = _ctx.Settings;
            if (s == null) return false;
            if (s.UseOllama) return true;
            return !string.IsNullOrEmpty(s.LlmApiKey);
        }

        /// <summary>
        /// 后台拉起引擎。
        ///
        /// ★ 0.5.36：启动过程必须有反馈。
        /// 旧实现只在**失败后**弹一句 Toast，成功之前界面上什么都不会变 ——
        /// 徽标一直写着"未启动"，用户盯着一个不动的红点干等十几秒，
        /// 自然会以为程序卡了、或者再去点一次「启动引擎」。
        /// 现在一进来就把徽标置为"正在启动本机索引…"（圆点呼吸闪烁），
        /// 结束后由 OnEngineTick 刷成"已就绪"或失败原因。
        /// </summary>
        private void AutoStartEngineIfConfigured()
        {
            if (_autoStartTried) return;
            if (!IsModelConfigured()) return;
            _autoStartTried = true;

            SetEngineStarting();

            Task.Run(delegate
            {
                string err = null;
                try
                {
                    // 已经在跑就跳过拉起，但仍要走完成回调 —— 否则徽标会停在"正在启动"，
                    // 一直等到 3 秒轮询才发现其实早就就绪了。
                    if (!_ctx.Engine.IsAlreadyUp())
                    {
                        _ctx.Engine.Start();
                        if (!_ctx.Engine.WaitHealthy(60))
                        {
                            int port = _ctx.Engine.ActualPort();
                            if (PortInUse(port)) err = "本机索引没能启动：端口 " + port + " 被占用";
                            else if (!string.IsNullOrEmpty(_ctx.Engine.LastStartError)) err = _ctx.Engine.LastStartError;
                            else err = "本机索引启动超时，请到「知识库」页检查程序路径与端口";
                        }
                    }
                }
                catch (Exception ex)
                {
                    err = "本机索引没能自动启动：" + ex.Message;
                }

                try
                {
                    BeginInvoke((Action)delegate
                    {
                        if (err != null) ShowToast(err);
                        OnEngineTick();   // 立刻刷一次状态，不等下一个 3 秒
                    });
                }
                catch { }
            });
        }

        private static bool PortInUse(int port)
        {
            try
            {
                System.Net.Sockets.TcpListener l = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, port);
                l.Start();
                l.Stop();
                return false;
            }
            catch { return true; }
        }

        private void OnEngineTick()
        {
            if (_polling) return;
            _polling = true;
            Task.Run(delegate
            {
                bool up = false;
                try { up = _ctx.Engine.IsAlreadyUp(); } catch { }
                try { BeginInvoke((Action)delegate { _polling = false; SetEngineState(up); }); }
                catch { _polling = false; }
            });
        }

        private void SetEngineState(bool up)
        {
            bool changed = !_engineKnown || up != _engineUp;
            _engineUp = up;
            _engineKnown = true;
            _pill.State = up ? EngineState.Up : EngineState.Down;
            if (changed)
            {
                _kbPage.SetEngineUp(up);
                _chatPage.RefreshEmpty();
            }
            if (up && !_legacyPasswordRotateAttempted && !_settingsLoadFailed &&
                SettingsStore.IsLegacyDefaultPassword(_ctx.Settings.AdminPassword) &&
                !_ctx.State.LegacyAdminPasswordRotated)
            {
                _legacyPasswordRotateAttempted = true;
                Task.Run(delegate
                {
                    string kbBefore = _ctx.State.KnowledgeBaseId ?? "";
                    string rotNotice;
                    bool rotated = _ctx.Store.TryRotateLegacyAdminPassword(_ctx.Settings, _ctx.State.LegacyAdminPasswordRotated,
                        delegate(string oldP, string newP)
                        {
                            string err;
                            return _ctx.Client.ChangePassword(oldP, newP, out err);
                        }, out rotNotice);
                    KnowledgeStats.LogDiagnostic("RotateLegacyOnline rotated=" + rotated +
                        " kbBefore=" + kbBefore + " kbAfter=" + (_ctx.State.KnowledgeBaseId ?? ""));
                    if (rotated)
                    {
                        _ctx.State.SecretsDpapiMigrated = true;
                        _ctx.State.LegacyAdminPasswordRotated = true;
                        _ctx.State.Save();
                    }
                    if (!IsDisposed && IsHandleCreated)
                    {
                        try
                        {
                            BeginInvoke((Action)delegate
                            {
                                if (rotated && _webSidebar != null && _webSidebar.IsActive)
                                    _webSidebar.PushSettings();
                                if (!string.IsNullOrEmpty(rotNotice))
                                    ShowToast(rotNotice);
                            });
                        }
                        catch { }
                    }
                });
            }

            if (_webSidebar != null && _webSidebar.IsActive)
            {
                _webSidebar.PushEngineAndStats(null);
                if (up && _ctx.NoteCount < 0) _webSidebar.RefreshStatsAsync();
            }
            else if (up && _ctx.NoteCount < 0)
            {
                _kbPage.RefreshStats();
            }
        }

        private static bool HasExistingEngineDb(AppSettings s)
        {
            try
            {
                if (s != null && !string.IsNullOrEmpty(s.EngineExePath))
                {
                    string engDir = Path.GetDirectoryName(s.EngineExePath);
                    if (!string.IsNullOrEmpty(engDir))
                    {
                        if (File.Exists(Path.Combine(engDir, "data\\noterag.db")) ||
                            File.Exists(Path.Combine(engDir, "data\\weknora.db")))
                            return true;
                    }
                }
                string localApp = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "NoteRAG");
                string[] fallbackDirs = new string[]
                {
                    Path.Combine(localApp, "engine-data"),
                    Path.Combine(localApp, "data")
                };
                for (int i = 0; i < fallbackDirs.Length; i++)
                {
                    if (File.Exists(Path.Combine(fallbackDirs[i], "noterag.db")) ||
                        File.Exists(Path.Combine(fallbackDirs[i], "weknora.db")))
                        return true;
                }
            }
            catch { }
            return false;
        }

        public void SetEngineStarting()
        {
            if (_pill != null) _pill.State = EngineState.Starting;
            if (_kbPage != null) _kbPage.SetEngineStarting();
            if (_chatPage != null) _chatPage.RefreshEmpty();
            if (_webSidebar != null && _webSidebar.IsActive) _webSidebar.PushEngineAndStats(null);
        }

        // ---- 关闭逻辑 ----
        private void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            bool busyIndexing = _firstRunIndexingActive ||
                (_kbPage != null && _kbPage.IsIndexing) ||
                (_webSidebar != null && _webSidebar.IsIndexing);
            if (busyIndexing)
            {
                if (!ConfirmStillClose())
                {
                    e.Cancel = true;
                    return;
                }
                if (_kbPage != null) _kbPage.CancelIndex();
                if (_webSidebar != null) _webSidebar.CancelIndex();

                for (int i = 0; i < 50 && ((_kbPage != null && _kbPage.IsIndexing) || (_webSidebar != null && _webSidebar.IsIndexing)); i++)
                    System.Threading.Thread.Sleep(100);
            }

            if (_engineTimer != null) _engineTimer.Stop();
            if (_webSidebar != null) { try { _webSidebar.Dispose(); } catch { } _webSidebar = null; }
            if (_trayIcon != null) { try { _trayIcon.Visible = false; _trayIcon.Dispose(); } catch { } _trayIcon = null; }

            // 投影层要显式收掉：它是个独立窗口，不收会在屏幕上留下一个白色小方块
            if (_shadow != null) { _shadow.Dispose(); _shadow = null; }
            if (_logo != null) { _logo.Dispose(); _logo = null; }

            // Q-02：仅本面板拉起的引擎才停止
            if (_ctx.Engine.StartedByThisPanel) _ctx.Engine.Stop();

            // ★ 0.5.33：嵌入服务必须跟着退出。
            if (_hotkeys != null) { try { _hotkeys.Dispose(); } catch { } _hotkeys = null; }
            OneNoteDockTracker.RestoreOneNoteLayout(ref _savedOneNoteLayout);
            LocalEmbeddingSetup.StopOwnedServer();

            if (!_closingForUpdate && !_closingBecauseOneNoteExited &&
                _ctx != null && _ctx.Settings != null && _ctx.Settings.CloseOneNoteOnExit)
            {
                CloseOneNoteGracefully();
            }
        }

        private static void CloseOneNoteGracefully()
        {
            try
            {
                System.Diagnostics.Process[] procs = System.Diagnostics.Process.GetProcessesByName("ONENOTE");
                for (int i = 0; i < procs.Length; i++)
                {
                    try
                    {
                        if (!procs[i].HasExited && procs[i].MainWindowHandle != IntPtr.Zero)
                            procs[i].CloseMainWindow();
                    }
                    catch { }
                    finally { try { procs[i].Dispose(); } catch { } }
                }
            }
            catch { }
        }

        private bool ConfirmStillClose()
        {
            Form dlg = new Form();
            dlg.FormBorderStyle = FormBorderStyle.None;
            dlg.StartPosition = FormStartPosition.CenterParent;
            dlg.ClientSize = Theme.Sz(368, 150);
            // 同样是无边框窗口，补上 2px 外缘线，避免和主窗口糊在一起
            dlg.Padding = new Padding(Theme.S(2));
            dlg.BackColor = Theme.Edge;
            dlg.ShowInTaskbar = false;
            dlg.TopMost = true;

            Label msg = new Label();
            msg.Text = "正在索引，关闭会中断本次索引。确定关闭吗？";
            msg.Font = Theme.FontBody;
            msg.ForeColor = Theme.Text;
            msg.AutoSize = false;
            msg.Bounds = Theme.Rect(22, 26, 324, 48);
            dlg.Controls.Add(msg);

            RoundedButton cont = new RoundedButton();
            cont.Primary = false;
            cont.Text = "继续索引";
            cont.Bounds = Theme.Rect(126, 96, 104, 34);
            cont.Click += delegate { dlg.DialogResult = DialogResult.Cancel; };
            dlg.Controls.Add(cont);

            RoundedButton close = new RoundedButton();
            close.Primary = true;
            close.Text = "仍要关闭";
            close.Bounds = Theme.Rect(240, 96, 104, 34);
            close.Click += delegate { dlg.DialogResult = DialogResult.OK; };
            dlg.Controls.Add(close);

            bool result = dlg.ShowDialog(this) == DialogResult.OK;
            dlg.Dispose();
            return result;
        }

        private void ApplyRegion()
        {
            if (WindowState != FormWindowState.Normal || _displayMode != PanelDisplayMode.Floating)
            {
                Region = null;
                return;
            }
            using (GraphicsPath p = Shape.Rounded(new Rectangle(0, 0, Width, Height), Theme.CardRadiusPx))
            {
                Region old = Region;
                Region = new Region(p);
                if (old != null) old.Dispose();
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (WindowState == FormWindowState.Minimized && !_minimizedWithOneNote)
            {
                OneNoteDockTracker.RestoreOneNoteLayout(ref _savedOneNoteLayout);
            }
            else if (WindowState == FormWindowState.Normal)
            {
                _minimizedWithOneNote = false;
                _lastMakeRoomSourceBounds = Rectangle.Empty;
                _lastMakeRoomSourceMax = false;
                _lastMakeRoomUtc = DateTime.MinValue;
            }
            if (!_uiReady) return;
            ApplyRegion();
            LayoutTitleBar();
            PositionToast();
        }
    }
}
