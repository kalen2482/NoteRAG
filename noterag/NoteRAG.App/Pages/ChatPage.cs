using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using NoteRAG.App.Ui;

namespace NoteRAG.App.Pages
{
    /// <summary>对话页：空态（示例问题）/ 气泡 / 思考中动效 / 来源 chip。</summary>
    public class ChatPage : PageBase
    {
        // 设计像素内边距 → 一律经 Theme.S() 换算（属性而非常量，避免静态初始化早于 Scale 赋值）。
        private static int PadL { get { return Theme.S(16); } }
        private static int PadR { get { return Theme.S(16); } }
        private static int PadT { get { return Theme.S(14); } }
        private static int PadB { get { return Theme.S(14); } }

        private Panel _scopeBar;
        private Label _scopeLabel;
        private ComboBox _scopeBox;
        private RoundedButton _btnOpenOneNote;
        private RoundedButton _btnAnalyzePage;
        private ScrollPanel _scroll;
        private Panel _composer;
        private RoundedField _inputField;
        private TextBox _input;
        private Label _cue;
        private RoundedButton _btnSend;

        // 发新消息时要强制滚到底（否则用户上翻过之后，新问题会出现在视口上方看不见）
        private bool _forceBottom;

        private Panel _empty;
        private IconBox _emptyIcon;
        private Label _emptyTitle, _emptyDesc, _emptyHint;
        private RoundedButton[] _sug;

        private List<ChatBubble> _bubbles = new List<ChatBubble>();
        private string _sessionId;
        private string _kbId;
        private bool _busy;
        private CancellationTokenSource _chatCts;

        // ★ 0.5.40：流式回答的 UI 合并（throttle）。
        //
        // 旧实现是「SSE 每来一个分片，就往 UI 线程排一个 BeginInvoke」，
        // 每个回调都要：重解析整段 markdown + 全量重排所有气泡 + 整块失效重绘。
        // 模型吐字一快（每秒几十个分片），UI 线程的消息队列就永远是满的，
        // WM_PAINT 排不上队 → 屏幕上只有零碎的滚动拷贝，旧像素没人擦 → 残影，
        // 顺带整个窗口发木。
        //
        // 现在后台线程只更新一份快照，UI 侧用 40ms 的节拍取最新值渲染一次：
        // 一秒钟最多 25 帧，既够顺滑，又把消息队列彻底让出来给绘制。
        private string _pendingAnswer;      // 后台线程写 / UI 线程读（string 赋值本身是原子的）
        private string _shownAnswer;
        private System.Windows.Forms.Timer _flushTimer;
        private ChatBubble _flushTarget;
        private bool _streamOpen;
        private bool _inLayout;

        private static readonly string[] Suggestions = new string[]
        {
            "我半年前记过的 Docker 部署坑有哪些",
            "A 客户和 B 客户的付款条款差异",
            "帮我把上次的会议纪要要点列出来"
        };

        public ChatPage(AppContext ctx) : base(ctx)
        {
            BuildUi();
        }

        private void BuildUi()
        {
            // 消息滚动区
            _scroll = new ScrollPanel();
            _scroll.Dock = DockStyle.Fill;
            _scroll.BackColor = Theme.Surface;
            _scroll.AutoScroll = true;
            _scroll.Resize += delegate { RelayoutMessages(); };
            Controls.Add(_scroll);

            // 顶部快捷工具栏：检索范围（全部 / 指定笔记本）+ 一键分析当前 OneNote 页面
            _scopeBar = new Panel();
            _scopeBar.Dock = DockStyle.Top;
            _scopeBar.Height = Theme.S(42);
            _scopeBar.BackColor = Theme.Bg;
            _scopeBar.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(Theme.Line, Theme.LineW))
                    e.Graphics.DrawLine(p, 0, _scopeBar.ClientSize.Height - 1, _scopeBar.ClientSize.Width, _scopeBar.ClientSize.Height - 1);
            };
            _scopeLabel = new Label { Text = "检索范围：", Font = Theme.FontSmall, ForeColor = Theme.Text2, AutoSize = true };
            _scopeBox = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = Theme.NativePt(9.5, FontStyle.Regular) };
            _scopeBox.Items.Add("全部笔记");
            _scopeBox.SelectedIndex = 0;
            _btnOpenOneNote = new RoundedButton { Text = "打开 OneNote", Primary = false, Font = Theme.FontSmall };
            _btnOpenOneNote.Click += delegate { if (Ctx != null && Ctx.Host != null) Ctx.Host.OpenOneNoteAndDock(); };
            _btnAnalyzePage = new RoundedButton { Text = "分析当前页", Primary = false, Font = Theme.FontSmall };
            _btnAnalyzePage.Click += delegate { if (Ctx != null && Ctx.Host != null) Ctx.Host.AnalyzeCurrentOneNotePage(); };
            _scopeBar.Controls.Add(_scopeLabel);
            _scopeBar.Controls.Add(_scopeBox);
            _scopeBar.Controls.Add(_btnOpenOneNote);
            _scopeBar.Controls.Add(_btnAnalyzePage);
            _scopeBar.Resize += delegate { LayoutScopeBar(); };
            Controls.Add(_scopeBar);
            LayoutScopeBar();

            // 底部输入区（更精致紧凑，避免与底部输入法条挤在一起）
            _composer = new Panel();
            _composer.Dock = DockStyle.Bottom;
            _composer.Height = Theme.S(56);
            _composer.BackColor = Theme.Surface;
            _composer.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(Theme.Line, Theme.LineW))
                    e.Graphics.DrawLine(p, 0, 0, _composer.ClientSize.Width, 0);
            };
            _composer.Resize += delegate { LayoutComposer(); };
            Controls.Add(_composer);

            _inputField = new RoundedField();
            _inputField.Height = Theme.S(36);
            _input = new TextBox();
            _input.Multiline = true;
            _inputField.Inner = _input;
            _input.Font = Theme.NativePt(10.5, FontStyle.Regular);
            _inputField.Controls.Add(_input);
            _composer.Controls.Add(_inputField);

            _cue = new Label();
            _cue.Text = "向你的 OneNote 笔记提问，Enter 发送…";
            _cue.Font = Theme.FontSecondary;
            _cue.ForeColor = Theme.Text3;
            _cue.AutoSize = false;
            _cue.BackColor = Theme.Surface;
            _cue.Click += delegate { _input.Focus(); };
            _inputField.Controls.Add(_cue);
            _cue.BringToFront();

            _input.TextChanged += delegate { UpdateCue(); };
            _input.Enter += delegate { UpdateCue(); };
            _input.Leave += delegate { UpdateCue(); };
            _input.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter && !e.Shift)
                {
                    e.SuppressKeyPress = true;
                    e.Handled = true;
                    if (!_busy) Send(null);
                }
            };

            _btnSend = new RoundedButton();
            _btnSend.Primary = true;
            _btnSend.Text = "发送";
            _btnSend.Font = Theme.FontSecondaryBold;
            _btnSend.Click += delegate
            {
                if (_busy) CancelCurrentChat();
                else Send(null);
            };
            _composer.Controls.Add(_btnSend);

            BuildEmptyState();

            LayoutComposer();
            UpdateCue();
        }

        private void BuildEmptyState()
        {
            _empty = new Panel();
            _empty.BackColor = Theme.Surface;
            _scroll.Controls.Add(_empty);

            _emptyIcon = new IconBox();
            _empty.Controls.Add(_emptyIcon);

            _emptyTitle = new Label();
            _emptyTitle.Text = "问我关于你 OneNote 笔记的任何事";
            _emptyTitle.Font = Theme.FontH2;
            _emptyTitle.ForeColor = Theme.Text;
            _emptyTitle.TextAlign = ContentAlignment.MiddleCenter;
            _emptyTitle.AutoSize = false;
            _empty.Controls.Add(_emptyTitle);

            _emptyDesc = new Label();
            _emptyDesc.Font = Theme.FontSecondary;
            _emptyDesc.ForeColor = Theme.Text2;
            _emptyDesc.TextAlign = ContentAlignment.MiddleCenter;
            _emptyDesc.AutoSize = false;
            _empty.Controls.Add(_emptyDesc);

            _emptyHint = new Label();
            // 0.5.36：这行提示原来是 8.25pt 的小字，而且是唯一一处解释"为什么不能提问"的地方，
            // 太小等于没说。抬到 FontSecondary，并允许两行。
            _emptyHint.Font = Theme.FontSecondary;
            _emptyHint.ForeColor = Theme.Danger;
            _emptyHint.TextAlign = ContentAlignment.MiddleCenter;
            _emptyHint.AutoSize = false;
            _emptyHint.Visible = false;
            _empty.Controls.Add(_emptyHint);

            _sug = new RoundedButton[Suggestions.Length];
            for (int i = 0; i < Suggestions.Length; i++)
            {
                string t = Suggestions[i];
                RoundedButton b = new RoundedButton();
                b.Primary = false;
                b.Text = t;
                b.Font = Theme.FontSecondary;
                b.Click += delegate { Send(t); };
                _empty.Controls.Add(b);
                _sug[i] = b;
            }
        }

        // ---- 布局 ----
        private int AvailWidth()
        {
            int w = _scroll.ClientSize.Width - PadL - PadR;
            if (w < Theme.S(200)) w = Theme.S(200);
            return w;
        }

        private void LayoutComposer()
        {
            if (_btnSend == null || _inputField == null) return;
            int w = _composer.ClientSize.Width;
            int pad = Theme.S(12);
            int btnW = Theme.S(68);
            int h = Theme.S(36);
            int top = (_composer.ClientSize.Height - h) / 2;
            _btnSend.Bounds = new Rectangle(w - pad - btnW, top, btnW, h);
            _inputField.Bounds = new Rectangle(pad, top,
                Math.Max(Theme.S(100), w - pad * 2 - btnW - Theme.S(8)), h);
            _inputField.LayoutInner();
            if (_cue != null)
                _cue.Bounds = new Rectangle(Theme.S(10), Theme.S(9),
                    Math.Max(Theme.S(60), _inputField.Width - Theme.S(20)), Theme.S(20));
        }

        private void CancelCurrentChat()
        {
            if (_chatCts != null)
            {
                try { _chatCts.Cancel(); } catch { }
            }
            Toast("已停止本次生成");
        }

        private void LayoutScopeBar()
        {
            if (_scopeBar == null || _scopeBox == null || _btnAnalyzePage == null || _btnOpenOneNote == null) return;
            int w = _scopeBar.ClientSize.Width;
            bool narrow = w < Theme.S(480);
            int pad = narrow ? Theme.S(10) : Theme.S(16);
            int gap = Theme.S(6);
            _scopeLabel.Visible = !narrow;
            int boxX = narrow ? pad : (pad + _scopeLabel.Width + Theme.S(4));
            int analyzeW = narrow ? Theme.S(86) : Theme.S(120);
            int openW = narrow ? Theme.S(96) : Theme.S(104);
            _btnAnalyzePage.Text = narrow ? "分析当前页" : "分析当前页面";
            _btnOpenOneNote.Text = "打开 OneNote";
            int rightEdge = w - pad;
            _btnAnalyzePage.Bounds = new Rectangle(rightEdge - analyzeW, Theme.S(6), analyzeW, Theme.S(28));
            _btnOpenOneNote.Bounds = new Rectangle(_btnAnalyzePage.Left - gap - openW, Theme.S(6), openW, Theme.S(28));
            int boxW = Math.Max(Theme.S(84), _btnOpenOneNote.Left - gap - boxX);
            _scopeLabel.Location = new Point(pad, Theme.S(12));
            _scopeBox.Bounds = new Rectangle(boxX, Theme.S(7), boxW, Theme.S(26));
        }

        private void RefreshScopeOptions()
        {
            if (_scopeBox == null) return;
            string prev = _scopeBox.SelectedItem as string;
            HashSet<string> notebooks = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                string dir = Ctx != null && Ctx.Settings != null ? Ctx.Settings.OneNoteDataDir : "";
                if (!string.IsNullOrEmpty(dir) && System.IO.Directory.Exists(dir))
                {
                    string[] subs = System.IO.Directory.GetDirectories(dir);
                    for (int i = 0; i < subs.Length; i++) notebooks.Add(new System.IO.DirectoryInfo(subs[i]).Name);
                }
            }
            catch { }
            try
            {
                List<string> mapped = new OneNotePageMap().ListNotebooks();
                for (int i = 0; i < mapped.Count; i++) notebooks.Add(mapped[i]);
            }
            catch { }

            List<string> sorted = new List<string>(notebooks);
            sorted.Sort(StringComparer.CurrentCultureIgnoreCase);
            _scopeBox.Items.Clear();
            _scopeBox.Items.Add("全部笔记");
            for (int i = 0; i < sorted.Count; i++) _scopeBox.Items.Add(sorted[i]);
            int idx = string.IsNullOrEmpty(prev) ? 0 : _scopeBox.Items.IndexOf(prev);
            _scopeBox.SelectedIndex = idx >= 0 ? idx : 0;
        }

        private string SelectedNotebookScope()
        {
            if (_scopeBox == null || _scopeBox.SelectedIndex <= 0) return "";
            return (_scopeBox.SelectedItem as string) ?? "";
        }

        private void UpdateCue()
        {
            if (_cue == null || _input == null) return;
            bool show = (_input.TextLength == 0) && !_input.Focused;
            _cue.Visible = show;
            if (show) _cue.BringToFront();
        }

        private void RelayoutMessages()
        {
            if (_scroll == null) return;
            // ★ 0.5.40：防重入。改 AutoScrollMinSize 可能让滚动条出现/消失，
            // 进而改变 ClientSize 触发 Resize → 又回到这里；而末尾的 Update() 也会
            // 同步跑一轮绘制。加个闸门，避免嵌套重排把位置算乱。
            if (_inLayout) return;
            _inLayout = true;

            // ★ 0.5.40：整段布局在"挂起绘制"下完成，结束后一次性重画。
            // 这是消除流式残影的关键 —— 否则中间的每一步都会被 Windows 立刻刷到屏幕上。
            _scroll.BeginBulkPaint();
            try
            {
                int avail = AvailWidth();
                int maxW = (int)(avail * 0.8);
                if (maxW < Theme.S(160)) maxW = Theme.S(160);

                // ---- 第一趟：只量宽高，算出内容总高 ----
                // 0.5.40 复盘：旧实现是「先按旧滚动偏移摆位置 → 再改 AutoScrollMinSize
                // → 再 ScrollToBottom」，摆位置用的偏移和最终偏移差一个量。
                // 结果是屏幕上先出现一帧"按旧偏移摆放"的画面，紧接着被滚走，
                // 旧位置那份内容留在原地 → 残影/叠压。
                // 改成两趟：先定滚动，再按**最终**偏移摆位置，中间态在结构上消失。
                int n = _bubbles.Count;
                int[] widths = new int[n];
                int y = PadT;
                for (int i = 0; i < n; i++)
                {
                    ChatBubble b = _bubbles[i];
                    int w = b.PreferredWidth(maxW);
                    widths[i] = w;
                    b.LayoutBubble(w);
                    y += b.Height + Theme.S(14);
                }
                int contentH = y + PadB;

                // ★ 先判断"这次重排之前用户是不是已经在底部"（v0.5.11）。
                // 流式回答期间每秒要重排很多次，若每次都无条件滚到底，用户想往上翻看前面的内容
                // 会被一路拽回来 —— 这是之前"滚动很难用"的主因。改成只在"本来就在底部"时跟随。
                int oldH = _scroll.AutoScrollMinSize.Height;
                int viewBottom = _scroll.ScrollY + _scroll.ClientSize.Height;
                bool wasAtBottom = _forceBottom || ((oldH - viewBottom) <= Theme.S(28));
                _forceBottom = false;

                // ---- ① 先定内容和滚动位置 ----
                _scroll.AutoScrollMinSize = new Size(0, contentH);
                if (wasAtBottom) _scroll.ScrollToBottom();

                // ---- ② 再按最终滚动偏移摆放气泡 ----
                // AutoScroll 打开时子控件的 Location 原点跟随视口：滚动后 WinForms 会把子控件
                // 反向平移，因此 Location 是「视口坐标」而不是「内容坐标」。
                // 这里读到的 AutoScrollPosition 已经是最终值，摆位置与滚动必然一致。
                Point off = _scroll.AutoScrollPosition;
                int yy = PadT;
                for (int i = 0; i < n; i++)
                {
                    ChatBubble b = _bubbles[i];
                    int x = b.IsUser ? (PadL + (avail - widths[i])) : PadL;
                    b.Location = new Point(x + off.X, yy + off.Y);
                    yy += b.Height + Theme.S(14);
                }

                LayoutEmpty();
            }
            finally
            {
                _scroll.EndBulkPaint();
                _inLayout = false;
            }
        }

        private void LayoutEmpty()
        {
            if (_empty == null) return;
            int avail = AvailWidth();
            int w = Math.Min(Theme.S(560), Math.Max(Theme.S(300), avail));
            _empty.Width = w;
            // 0.5.36：334 → 382。字号整体上调、提示文案改为两句式后，旧高度会把最后一条
            // 示例问题挤出可视区。
            _empty.Height = Theme.S(382);
            _empty.Left = PadL + (avail - w) / 2;
            _empty.Top = Math.Max(PadT, (_scroll.ClientSize.Height - _empty.Height) / 2);

            _emptyIcon.Bounds = new Rectangle((w - Theme.S(52)) / 2, 0, Theme.S(52), Theme.S(52));
            _emptyTitle.Bounds = new Rectangle(0, Theme.S(66), w, Theme.S(30));
            _emptyDesc.Bounds = new Rectangle(0, Theme.S(102), w, Theme.S(58));
            _emptyHint.Bounds = new Rectangle(0, Theme.S(164), w, Theme.S(44));
            for (int i = 0; i < _sug.Length; i++)
                _sug[i].Bounds = new Rectangle(0, Theme.S(216) + i * Theme.S(50), w, Theme.S(42));
        }

        // ---- 空态刷新 ----
        public void RefreshEmpty()
        {
            if (_emptyDesc == null) return;

            // 空态只在没有任何消息时出现；这里显式恢复，避免隐藏后（如切页、引擎状态变化）
            // 出现"没有消息却也不显示空态"的白板。
            _empty.Visible = (_bubbles.Count == 0);

            string n = Ctx.NoteCount < 0 ? "…" : Ctx.NoteCount.ToString();
            bool engineUp = Ctx.Host != null && Ctx.Host.EngineUp;
            bool starting = Ctx.Host != null && Ctx.Host.EngineStarting;
            // 第二行原文是"内容不会离开这台电脑，答案都会标注来源笔记。"（v0.5.10 改）。
            // 用云端模型问答时，问题与检索到的笔记片段**确实会**发到模型服务，所以"不会离开这台电脑"
            // 是不准确的。改成把两件事分开说清楚：存哪儿（本机）、什么时候出去（提问时）。
            // ★ 0.5.34：0 篇时不能再说"已建好索引"。这是本页最容易误导人的一句话 ——
            // 索引明明是空的，界面却说建好了，用户只会怀疑 AI。
            // ★ 0.5.36：拿不到数字时**不要把底层报错原样贴出来**。
            // 旧实现会显示"暂时读不到索引状态：读取知识库状态失败：无法登录本地引擎（HTTP 0）"——
            // 这串字对一个只想问笔记的人来说全是噪音，而且看起来像程序坏了。
            // 技术原因留在「知识库」页那行小字里（那里是排障的地方），这里只说人话 + 一句去向。
            // ★ 0.5.36：这一块的文案职责重新划分 —— **一个状态只在一个地方说一次**。
            //   · _emptyDesc（正文位）：说明"当前处于什么状态、会发生什么"；
            //   · _emptyHint（提示位）：只在"配置缺失"时用，指路到设置页。
            // 之前两处都在讲"引擎没开/正在启动"，同一屏里说两遍，读起来像复读。
            if (Ctx.NoteCount < 0)
            {
                if (starting)
                    _emptyDesc.Text = "正在启动本机索引（负责翻找你的笔记正文）…\r\n第一次打开需要十几秒，稍等即可提问。";
                else if (!engineUp)
                    _emptyDesc.Text = "本机索引还没开启 —— 它是帮你翻找笔记正文的本机服务。\r\n到「知识库」页点「启动引擎」，回来就能提问。";
                else
                    _emptyDesc.Text = "正在读取笔记的索引状态…";
            }
            else if (Ctx.NoteCount == 0)
                _emptyDesc.Text = "还没有可检索的笔记。\n先到「知识库」页点一次「一键索引」，把 OneNote 笔记同步进来。";
            else
                _emptyDesc.Text = "你的 " + n + " 篇笔记已在本机建好索引。\n笔记与索引都存在本机；提问时相关内容会发送到你配置的模型服务。";

            // 引擎相关的说明已经写在 _emptyDesc 里了，这里不再重复；
            // 只有"模型没配"这一条要单独提示 —— 它跟引擎无关，用户很容易忽略。
            bool engineBlocked = starting || !engineUp;
            if (!engineBlocked && !ModelConfigured())
            {
                _emptyHint.Text = "还没配置回答用的模型，先到「设置」页填写访问密钥。";
                _emptyHint.Visible = true;
            }
            else
            {
                _emptyHint.Visible = false;
            }
            // 提示语不是错误，别用报警色红字；真正的问题（引擎没开/没配模型）才值得显眼。
            _emptyHint.ForeColor = Theme.Text2;
            LayoutEmpty();
        }

        public override void OnEnter()
        {
            RefreshScopeOptions();
            RefreshEmpty();
        }

        public void PrefillQuestion(string text)
        {
            if (String.IsNullOrWhiteSpace(text)) return;
            _input.Text = text;
            _input.SelectionStart = _input.TextLength;
            _input.Focus();
            UpdateCue();
        }

        private bool ModelConfigured()
        {
            return Ctx.Settings.UseOllama || !string.IsNullOrEmpty(Ctx.Settings.LlmApiKey);
        }

        // ---- 流式渲染节拍（0.5.40）----

        /// <summary>开始接收流式内容：启动 40ms 渲染节拍。</summary>
        private void StartStreamFlush(ChatBubble target)
        {
            _flushTarget = target;
            _pendingAnswer = null;
            _shownAnswer = null;
            _streamOpen = true;
            if (_flushTimer == null)
            {
                _flushTimer = new System.Windows.Forms.Timer();
                _flushTimer.Interval = 40;
                _flushTimer.Tick += delegate { FlushStream(); };
            }
            _flushTimer.Start();
        }

        /// <summary>UI 线程节拍：只在快照真的变了时重绘一次。</summary>
        private void FlushStream()
        {
            if (!_streamOpen || _flushTarget == null) return;
            string s = _pendingAnswer;
            if (s == null || s == _shownAnswer) return;
            _shownAnswer = s;
            _flushTarget.SetThinking(false);
            _flushTarget.SetText(s);
            RelayoutMessages();
        }

        /// <summary>结束流式：停节拍，并把最后一份快照补上（防止末尾几个分片没赶上节拍）。</summary>
        private void StopStreamFlush()
        {
            _streamOpen = false;
            if (_flushTimer != null) _flushTimer.Stop();
        }

        // ---- 发送 ----
        private void Send(string fixedText)
        {
            string q = fixedText == null ? "" : fixedText.Trim();
            if (q.Length == 0) q = _input.Text.Trim();
            if (q.Length == 0) { Toast("先说点什么吧"); return; }
            if (_busy) return;

            if (Ctx.Host != null && !Ctx.Host.EngineUp)
            {
                Toast(Ctx.Host.EngineStarting
                    ? "本机索引正在启动，等它就绪后会自动可用"
                    : "本机索引还没开启，到「知识库」页点「启动引擎」");
                return;
            }
            if (!ModelConfigured()) { Toast("请先在设置页配置模型"); return; }
            if (Ctx.Settings.UseLocalEmbedding && !LocalEmbeddingSetup.ModelDownloaded(Ctx.Settings))
            {
                Toast("正在转到本地模型准备向导…");
                Ctx.Host.StartLocalEmbeddingSetupAndIndex();
                return;
            }

            _input.Clear();
            UpdateCue();
            if (_empty != null) _empty.Visible = false;

            _forceBottom = true;        // 用户刚发问，一定要让他看见自己的问题
            AddUserBubble(q);
            ChatBubble ai = AddAiBubble();
            ai.SetThinking(true);
            RelayoutMessages();

            _busy = true;
            _btnSend.Primary = false;
            _btnSend.Text = "停止";
            _btnSend.Enabled = true;
            _chatCts = new CancellationTokenSource();
            CancellationToken token = _chatCts.Token;
            string question = q;

            Action<string> setStage = delegate(string stage)
            {
                RunOnUi(delegate { ai.SetThinkingText(stage); RelayoutMessages(); });
            };

            Task.Run(delegate
            {
                try
                {
                    if (Ctx.Settings.UseLocalEmbedding && !LocalEmbeddingSetup.IsPrepared(Ctx.Settings))
                    {
                        setStage("正在启动内置向量模型…");
                        LocalEmbeddingSetup.Prepare(Ctx.Settings, null, token);
                    }
                    token.ThrowIfCancellationRequested();
                    setStage("正在检索笔记…");
                    Ctx.Client.Login();
                    // ★ 0.5.34：不再信 state 里那个"上次用的库 id"。
                    // 只要嵌入模型换过，那个 id 指向的库里的向量和现在的查询向量就不在同一空间：
                    // 库里明明有 78 篇、状态全是"已索引"，检索却一条都打不中，还不报任何错。
                    // 现在统一走模型校验：同名库若绑的是别的模型，会自动新建一个并提示去索引。
                    string embModelId = Ctx.Client.EnsureEmbeddingModel();
                    bool createdKb;
                    _kbId = Ctx.Client.EnsureKnowledgeBaseEx(
                        Ctx.Settings.KnowledgeBaseName, embModelId, Ctx.Settings.EmbeddingModel, out createdKb);
                    if (!string.Equals(Ctx.State.KnowledgeBaseId ?? "", _kbId ?? "", StringComparison.Ordinal))
                    {
                        Ctx.State.KnowledgeBaseId = _kbId;
                        Ctx.State.Save();
                    }

                    if (createdKb)
                    {
                        RunOnUi(delegate
                        {
                            ai.SetThinking(false);
                            ai.SetText("已为当前嵌入模型建立新的知识库（旧库保留未动）。\n\n请先到「知识库」页点一次「一键索引」，把笔记写入新库后再提问——否则这个库是空的，检索不到任何正文。");
                            RelayoutMessages();
                        });
                        return;
                    }
                    if (string.IsNullOrEmpty(_sessionId))
                        _sessionId = Ctx.Client.CreateSession("NoteRAG 会话");

                    // Do an explicit KB search and attach bounded note excerpts to the
                    // request. The knowledge-chat endpoint's own retrieval remains enabled;
                    // this makes the actual evidence visible to the model even when its
                    // configured chat prompt fails to use the retrieval context.
                    string scopeNotebook = "";
                    RunOnUi(delegate { scopeNotebook = SelectedNotebookScope(); });
                    string searchRoot = Ctx.Settings.OneNoteDataDir;

                    List<ChatReference> retrieved = new List<ChatReference>();
                    string searchWarning = "";
                    try { retrieved = Ctx.Client.SearchKnowledge(question, _kbId); }
                    catch (Exception ex) { searchWarning = ex.Message; }
                    if (!string.IsNullOrEmpty(scopeNotebook))
                    {
                        retrieved = ChatGrounding.FilterByNotebookScope(
                            retrieved, scopeNotebook, Ctx.Sources, Ctx.Settings.OneNoteDataDir);
                    }
                    List<ChatReference> localMatches = new List<ChatReference>();
                    if (!string.IsNullOrEmpty(scopeNotebook))
                    {
                        string scopedDir = !string.IsNullOrEmpty(searchRoot) ? System.IO.Path.Combine(searchRoot, scopeNotebook) : "";
                        if (!string.IsNullOrEmpty(scopedDir) && System.IO.Directory.Exists(scopedDir))
                            localMatches = LocalNoteSearch.Search(scopedDir, question, 6);
                    }
                    else
                    {
                        localMatches = LocalNoteSearch.Search(searchRoot, question, 4);
                    }
                    if (localMatches.Count > 0)
                    {
                        List<ChatReference> merged = new List<ChatReference>(localMatches);
                        if (retrieved != null)
                            for (int i = 0; i < retrieved.Count && merged.Count < 8; i++)
                            {
                                ChatReference remote = retrieved[i];
                                if (remote == null || string.IsNullOrWhiteSpace(remote.Content)) continue;
                                bool duplicate = false;
                                for (int j = 0; j < merged.Count; j++)
                                    if (!string.IsNullOrEmpty(remote.FileName) && string.Equals(remote.FileName, merged[j].FileName, StringComparison.OrdinalIgnoreCase)) { duplicate = true; break; }
                                if (!duplicate) merged.Add(remote);
                            }
                        retrieved = merged;
                    }
                    bool hasTextEvidence = false;
                    if (retrieved != null)
                        for (int i = 0; i < retrieved.Count; i++)
                            if (retrieved[i] != null && !string.IsNullOrWhiteSpace(retrieved[i].Content)) { hasTextEvidence = true; break; }

                    if (!hasTextEvidence && !string.IsNullOrEmpty(scopeNotebook))
                    {
                        RunOnUi(delegate
                        {
                            ai.SetThinking(false);
                            ai.SetText("在当前选中的笔记本「" + scopeNotebook + "」中未检索到与该问题相关的笔记内容。\n\n如需检索其他笔记本，请切换范围至「全部笔记」后再提问。");
                            RelayoutMessages();
                        });
                        return;
                    }

                    if (!hasTextEvidence && ChatGrounding.IsNoteQuestion(question) && localMatches.Count == 0)
                    {
                        RunOnUi(delegate
                        {
                            ai.SetThinking(false);
                            string detail = string.IsNullOrEmpty(searchWarning) ? "" : "\n（检索出错：" + searchWarning + "）";
                            // 旧文案是给排障的人看的（"目录或标题存在，不等于正文已经建立可检索索引"），
                            // 对普通用户来说既长又没有可执行动作。这里只留"没找到 + 该怎么办"。
                            ai.SetText("这次没有在你的笔记里找到和这个问题相关的原文。\n\n" +
                                "可以试试：\n" +
                                "· 用笔记里出现过的关键词或标题来问\n" +
                                "· 新写的笔记，先到「知识库」页点一次「一键索引」再问" + detail);
                            RelayoutMessages();
                        });
                        return;
                    }

                    StringBuilder acc = new StringBuilder();
                    string groundedQuestion = ChatGrounding.BuildQuery(question, retrieved);
                    // ★ 0.5.40：启动渲染节拍（必须在流式开始前跑在 UI 线程上）。
                    RunOnUi(delegate { StartStreamFlush(ai); });
                    ChatAnswer ans = Ctx.Client.ChatStream(_sessionId, groundedQuestion, _kbId, delegate(ChatFrame f)
                    {
                        if (f != null && f.ResponseType == "answer" && f.Content != null)
                        {
                            acc.Append(f.Content);
                            // ★ 0.5.40：这里只更新快照，**不再**每来一个分片就排一个
                            // BeginInvoke 去重解析 markdown + 全量重排。渲染交给 40ms 节拍。
                            // 快照是"到目前为止的全文"，所以丢掉中间某一帧不会有任何损失。
                            _pendingAnswer = acc.ToString();
                        }
                    }, token);

                    // ★ 0.5.33：来源解析挪到后台。
                    // SourceResolver 会按文件名递归遍历整个导出目录（一条回答最多 8 个来源 = 8 次全盘遍历），
                    // 旧实现把它放在 RunOnUi 里同步执行，于是"答案出来的那一刻窗口卡一下"。
                    List<SourceInfo> srcs = new List<SourceInfo>();
                    if (!ans.HasError)
                    {
                        List<ChatReference> citations = ans.Sources;
                        if ((citations == null || citations.Count == 0) && retrieved != null) citations = retrieved;
                        if (citations != null)
                        {
                            for (int i = 0; i < citations.Count; i++)
                            {
                                ChatReference reference = citations[i];
                                if (reference == null ||
                                    (string.IsNullOrEmpty(reference.Title) && string.IsNullOrEmpty(reference.FileName)))
                                    continue;
                                srcs.Add(Ctx.Sources.Resolve(reference, Ctx.Settings.OneNoteDataDir));
                            }
                        }
                    }

                    RunOnUi(delegate
                    {
                        StopStreamFlush();      // ★ 0.5.40：先停下渲染节拍，再落最终结果
                        ai.SetThinking(false);
                        if (ans.Aborted)
                        {
                            string partial = string.IsNullOrEmpty(ans.Text) ? acc.ToString() : ans.Text;
                            string reasonSuffix = string.IsNullOrWhiteSpace(ans.AbortReason) ? "" : ("（" + ans.AbortReason.Trim() + "）");
                            if (string.IsNullOrEmpty(partial))
                            {
                                ai.SetTextError("⚠ 网络连接中断，未能收到模型回复" + reasonSuffix + "。请重试或检查模型服务网络连通性。");
                            }
                            else
                            {
                                ai.SetText(partial + "\n\n⚠ 回答因网络中断被截断" + reasonSuffix);
                                ai.SetSources(srcs);
                            }
                        }
                        else if (ans.HasError)
                        {
                            ai.SetTextError("出错：" + ans.ErrorMessage);
                        }
                        else
                        {
                            ai.SetText(string.IsNullOrEmpty(ans.Text) ? "（没有返回内容）" : ans.Text);
                            // 只显示真实得到的来源；空来源不占用气泡区域。
                            ai.SetSources(srcs);
                        }
                        RelayoutMessages();
                    });
                }
                catch (Exception ex)
                {
                    RunOnUi(delegate
                    {
                        StopStreamFlush();
                        ai.SetThinking(false);
                        ai.SetTextError("出错：" + ex.Message);
                        RelayoutMessages();
                    });
                }
                finally
                {
                    RunOnUi(delegate
                    {
                        StopStreamFlush();
                        _busy = false;
                        _btnSend.Primary = true;
                        _btnSend.Text = "发送";
                        _btnSend.Enabled = true;
                    });
                }
            });
        }

        private void AddUserBubble(string text)
        {
            ChatBubble b = new ChatBubble();
            b.IsUser = true;
            b.SetText(text);
            b.LayoutBubble(b.PreferredWidth((int)(AvailWidth() * 0.8)));
            WireMessageActions(b);
            _scroll.Controls.Add(b);
            b.BringToFront();
            _bubbles.Add(b);
            if (_empty != null) _empty.Visible = false;
            RelayoutMessages();
        }

        private ChatBubble AddAiBubble()
        {
            ChatBubble b = new ChatBubble();
            b.IsUser = false;
            b.Markdown = true;      // ★ AI 回答按 markdown 渲染（标题/表格/列表/代码块）
            b.SetThinking(true);
            b.LayoutBubble(b.PreferredWidth((int)(AvailWidth() * 0.8)));
            WireMessageActions(b);
            b.SourceClicked += delegate(SourceInfo si) { OnSourceClick(si); };
            b.OriginalClicked += delegate { OnOriginalClick(b); };
            _scroll.Controls.Add(b);
            b.BringToFront();
            _bubbles.Add(b);
            if (_empty != null) _empty.Visible = false;
            RelayoutMessages();
            return b;
        }

        private void WireMessageActions(ChatBubble bubble)
        {
            bubble.MessageCopied += delegate { Toast("已复制到剪贴板"); };
            bubble.ActionFailed += delegate(string message) { Toast(message); };
        }

        // #12 点击来源 chip
        private void OnSourceClick(SourceInfo si)
        {
            NavigateSourceAsync(si);
        }

        // #13 查看原文
        private void OnOriginalClick(ChatBubble bubble)
        {
            List<SourceInfo> srcs = bubble.Sources;
            if (srcs == null || srcs.Count == 0)
            {
                Toast("无法定位到该笔记（来源信息不完整）");
                return;
            }
            NavigateSourceAsync(srcs[0]);
        }

        private void NavigateSourceAsync(SourceInfo source)
        {
            if (Ctx.Navigator == null) return;
            // OneNote COM 自动化要求调用线程是 STA；Task.Run 的线程池线程是 MTA，
            // 在 MTA 下 NavigateTo 偶尔会静默失效（点了没反应）。这里显式起一个 STA 线程执行跳转，
            // 同时在后台执行，避免启动 OneNote 时卡住聊天窗口。
            Thread navThread = new Thread(delegate() { Ctx.Navigator.Navigate(source); });
            navThread.SetApartmentState(ApartmentState.STA);
            navThread.IsBackground = true;
            navThread.Start();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_chatCts != null)
                {
                    try { _chatCts.Cancel(); } catch { }
                }
                if (_flushTimer != null) { _flushTimer.Stop(); _flushTimer.Dispose(); _flushTimer = null; }
                _streamOpen = false;
            }
            base.Dispose(disposing);
        }

        // 空态图标（自绘圆角浅紫底 + 对话图标）
        private class IconBox : Control
        {
            public IconBox()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                         ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Theme.Surface;
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(BackColor);
                using (GraphicsPath p = Shape.Rounded(new Rectangle(0, 0, Width - 1, Height - 1), Theme.S(14)))
                using (SolidBrush b = new SolidBrush(Theme.PrimarySoft)) g.FillPath(b, p);
                Icons.DrawChat(g, new RectangleF((Width - Theme.S(26)) / 2f, (Height - Theme.S(26)) / 2f,
                    Theme.S(26), Theme.S(26)), Theme.Primary);
            }
        }
    }
}
