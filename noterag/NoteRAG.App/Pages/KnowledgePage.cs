using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Net.Sockets;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using NoteRAG.App.Ui;
using ProgressBar = NoteRAG.App.Ui.ProgressBar;

namespace NoteRAG.App.Pages
{
    /// <summary>知识库页：统计卡 / 引擎状态卡 / 索引卡 / 已收录笔记表。</summary>
    public class KnowledgePage : PageBase
    {
        // 设计像素 → 经 Theme.S() 换算（属性而非常量，避免静态初始化早于 Scale 赋值）。
        private static int Pad { get { return Theme.S(22); } }

        private Panel _host;

        private CardPanel[] _statCards = new CardPanel[3];
        private Label _statPagesValue, _statNotesValue, _statTimeValue;
        private Label _statsHint;          // 统计数字取不到时，说明"为什么是—"
        private bool _lastReachable;       // 上一次统计是否成功读到引擎
        private int _statsAttempts;        // 引擎刚起来时的有限重试次数

        private CardPanel _engineCard;
        private Label _engineTitle, _engineHint;
        private RoundedButton _engineBtn;

        private CardPanel _indexCard;
        private Label _indexTitle, _indexStatus;
        private ProgressBar _progress;
        private RoundedButton _btnIndex, _btnOpenFolder, _btnRebuild;

        private CardPanel _notesCard;
        private Label _notesTitle;
        private NotesTable _table;

        private bool _engineUp;
        private bool _indexing;
        private CancellationTokenSource _cts;

        // 索引卡的默认说明。多个状态会改写这行字（未启动 / 启动中 / 索引中 / 完成 / 警示），
        // 引擎恢复可用时必须能把它还原回去，否则会一直停在"未启动"这种过期结论上。
        private const string IndexIdleText =
            "先把 OneNote 笔记导出成本机的 Markdown 副本，再把有变化的部分写入索引；没改过的会跳过。";

        // ★ 0.5.36：界面上一律不再说"引擎未启动"。
        // 用户原话是"并不理解引擎未启动是什么意思"——他说得对：引擎是内部实现，
        // 用户需要知道的只有两件事：这东西管什么、不开会怎样。所以每句都带上后果。
        private const string IndexDownText =
            "本机索引还没开启。它负责在你提问时翻找笔记正文，不开就一篇都搜不到。";
        private const string IndexStartingText =
            "正在启动本机索引…第一次启动需要十几秒，请稍等，不要重复点击。";

        public KnowledgePage(AppContext ctx) : base(ctx)
        {
            BuildUi();
        }

        private void BuildUi()
        {
            _host = new Panel();
            _host.Dock = DockStyle.Fill;
            _host.BackColor = Theme.Surface;
            _host.AutoScroll = true;
            _host.Resize += delegate { LayoutContent(); };
            Controls.Add(_host);

            // ---- 统计卡 ----
            _statCards[0] = MakeStatCard("可检索页面", out _statPagesValue);
            _statCards[1] = MakeStatCard("笔记本", out _statNotesValue);
            _statCards[2] = MakeStatCard("上次索引时间", out _statTimeValue);
            _statPagesValue.Text = "0";
            _statNotesValue.Text = "0";
            _statTimeValue.Text = "—";

            _statsHint = new Label();
            _statsHint.Font = Theme.FontSmall;
            _statsHint.ForeColor = Theme.Text2;
            _statsHint.AutoSize = false;
            _statsHint.Visible = false;
            _host.Controls.Add(_statsHint);

            // ---- 引擎卡 ----
            _engineCard = new CardPanel();
            _host.Controls.Add(_engineCard);

            _engineTitle = new Label();
            _engineTitle.Text = "引擎状态";
            _engineTitle.Font = Theme.FontBodyBold;
            _engineTitle.ForeColor = Theme.Text;
            _engineTitle.AutoSize = true;
            _engineCard.Controls.Add(_engineTitle);

            _engineHint = new Label();
            _engineHint.Font = Theme.FontSecondary;
            _engineHint.ForeColor = Theme.Text2;
            _engineHint.AutoSize = false;
            _engineCard.Controls.Add(_engineHint);

            _engineBtn = new RoundedButton();
            _engineBtn.Primary = true;
            _engineBtn.Text = "启动引擎";
            _engineBtn.Click += delegate { OnEngineClick(); };
            _engineCard.Controls.Add(_engineBtn);

            // ---- 索引卡 ----
            _indexCard = new CardPanel();
            _host.Controls.Add(_indexCard);

            _indexTitle = new Label();
            _indexTitle.Text = "从 OneNote 同步笔记并建立索引";
            _indexTitle.Font = Theme.FontBodyBold;
            _indexTitle.ForeColor = Theme.Text;
            _indexTitle.AutoSize = true;
            _indexCard.Controls.Add(_indexTitle);

            _indexStatus = new Label();
            _indexStatus.Font = Theme.FontSecondary;
            _indexStatus.ForeColor = Theme.Text2;
            _indexStatus.AutoSize = false;
            _indexStatus.Text = IndexIdleText;
            _indexCard.Controls.Add(_indexStatus);

            _progress = new ProgressBar();
            _indexCard.Controls.Add(_progress);

            _btnIndex = new RoundedButton();
            _btnIndex.Primary = true;
            _btnIndex.Text = "一键索引";
            _btnIndex.Click += delegate { StartIndex(false); };
            _indexCard.Controls.Add(_btnIndex);

            _btnOpenFolder = new RoundedButton();
            _btnOpenFolder.Primary = false;
            _btnOpenFolder.Text = "打开笔记文件夹";
            _btnOpenFolder.Click += delegate { OnOpenFolder(); };
            _indexCard.Controls.Add(_btnOpenFolder);

            // 重建索引：唯一能穿透"文件没变就跳过"的出口。
            // 平时的按钮保持增量（快、不重复嵌），一旦怀疑索引本身不对，用这个重来一遍。
            _btnRebuild = new RoundedButton();
            _btnRebuild.Primary = false;
            _btnRebuild.Text = "重建索引";
            _btnRebuild.Click += delegate { OnRebuildClick(); };
            _indexCard.Controls.Add(_btnRebuild);

            // ---- 已收录笔记卡 ----
            _notesCard = new CardPanel();
            _host.Controls.Add(_notesCard);

            _notesTitle = new Label();
            _notesTitle.Text = "已收录的笔记";
            _notesTitle.Font = Theme.FontBodyBold;
            _notesTitle.ForeColor = Theme.Text;
            _notesTitle.AutoSize = true;
            _notesCard.Controls.Add(_notesTitle);

            _table = new NotesTable();
            _notesCard.Controls.Add(_table);

            LayoutContent();
        }

        private CardPanel MakeStatCard(string caption, out Label value)
        {
            CardPanel c = new CardPanel();
            c.FillColor = Theme.Bg;
            c.BorderColor = Theme.Bg;
            c.Radius = Theme.Radius;
            _host.Controls.Add(c);

            Label v = new Label();
            v.Font = Theme.FontBig;
            v.ForeColor = Theme.Text;
            v.AutoSize = true;
            v.Text = "0";
            c.Controls.Add(v);

            Label cap = new Label();
            cap.Text = caption;
            cap.Font = Theme.FontSmall;
            cap.ForeColor = Theme.Text2;
            cap.AutoSize = true;
            c.Controls.Add(cap);

            value = v;
            return c;
        }

        private void LayoutContent()
        {
            if (_host == null) return;
            if (_statCards[0] == null) return;
            int contentW = _host.ClientSize.Width - Pad * 2;
            if (contentW < Theme.S(300)) contentW = Theme.S(300);

            int y = Theme.S(20);

            // 统计卡（3 列，窄侧边栏自动收紧字号与边距，确保「昨天 17:52」等完整显示不裁切）
            bool narrow = contentW < Theme.S(500);
            int gap = narrow ? Theme.S(8) : Theme.S(12);
            int sw = (contentW - gap * 2) / 3;
            int cardH = Theme.S(70);
            int innerX = narrow ? Theme.S(10) : Theme.S(14);
            for (int i = 0; i < 3; i++)
            {
                CardPanel c = _statCards[i];
                c.Bounds = new Rectangle(Pad + (sw + gap) * i, y, sw, cardH);
                Label v = (i == 0) ? _statPagesValue : (i == 1 ? _statNotesValue : _statTimeValue);
                v.AutoSize = false;
                v.AutoEllipsis = true;
                if (i == 2) v.Font = narrow ? Theme.FontBodyBold : Theme.FontH2;
                else v.Font = narrow ? Theme.FontH2 : Theme.FontBig;
                v.Bounds = new Rectangle(innerX, Theme.S(10), Math.Max(Theme.S(40), sw - innerX * 2), Theme.S(28));
                v.TextAlign = ContentAlignment.MiddleLeft;
                Label cap = FindCaption(c);
                if (cap != null)
                {
                    cap.AutoSize = false;
                    cap.Bounds = new Rectangle(innerX, Theme.S(42), Math.Max(Theme.S(40), sw - innerX * 2), Theme.S(20));
                }
            }
            y += cardH + Theme.S(14);

            // 统计失败的原因（只在需要时占位，避免常态多一行空白）
            if (_statsHint != null)
            {
                if (_statsHint.Visible)
                {
                    int hh = Measure(_statsHint.Text, Theme.FontSmall, contentW);
                    _statsHint.Bounds = new Rectangle(Pad, y - Theme.S(6), contentW, hh);
                    y += hh + Theme.S(2);
                }
                else
                {
                    _statsHint.Bounds = new Rectangle(Pad, y, contentW, 0);
                }
            }

            // 引擎卡
            _engineCard.Bounds = new Rectangle(Pad, y, contentW, Theme.S(80));
            _engineTitle.Location = new Point(Theme.S(16), Theme.S(14));
            _engineHint.Bounds = new Rectangle(Theme.S(16), Theme.S(40),
                Math.Max(Theme.S(120), contentW - Theme.S(148)), Theme.S(24));
            _engineBtn.Bounds = new Rectangle(contentW - Theme.S(16) - Theme.S(96), Theme.S(22), Theme.S(96), Theme.S(34));
            y += Theme.S(80) + Theme.S(14);

            // 索引卡（窄侧边栏下 3 个按钮按容器宽自适应等分，绝不溢出裁切）
            int innerW = contentW - Theme.S(32);
            int sh = Measure(_indexStatus.Text, Theme.FontSecondary, innerW);
            int ih = Theme.S(126) + sh;
            _indexCard.Bounds = new Rectangle(Pad, y, contentW, ih);
            _indexTitle.Location = new Point(Theme.S(16), Theme.S(14));
            _indexStatus.Bounds = new Rectangle(Theme.S(16), Theme.S(38), innerW, sh);
            _progress.Bounds = new Rectangle(Theme.S(16), Theme.S(38) + sh + Theme.S(12), innerW, Theme.S(6));
            int by = Theme.S(38) + sh + Theme.S(12) + Theme.S(6) + Theme.S(16);
            if (innerW < Theme.S(380))
            {
                int bgap = Theme.S(8);
                int bw = (innerW - bgap * 2) / 3;
                _btnOpenFolder.Text = "打开目录";
                _btnIndex.Bounds = new Rectangle(Theme.S(16), by, bw, Theme.S(34));
                _btnOpenFolder.Bounds = new Rectangle(Theme.S(16) + bw + bgap, by, bw, Theme.S(34));
                _btnRebuild.Bounds = new Rectangle(Theme.S(16) + (bw + bgap) * 2, by, innerW - (bw + bgap) * 2, Theme.S(34));
            }
            else
            {
                _btnOpenFolder.Text = "打开笔记文件夹";
                _btnIndex.Bounds = new Rectangle(Theme.S(16), by, Theme.S(104), Theme.S(34));
                _btnOpenFolder.Bounds = new Rectangle(Theme.S(16) + Theme.S(104) + Theme.S(10), by, Theme.S(140), Theme.S(34));
                _btnRebuild.Bounds = new Rectangle(Theme.S(16) + Theme.S(104) + Theme.S(10) + Theme.S(140) + Theme.S(10), by, Theme.S(104), Theme.S(34));
            }
            y += ih + Theme.S(14);

            // 已收录笔记卡
            int tableH = NotesTable.HeightFor(_table.Rows.Count);
            int nh = Theme.S(40) + tableH + Theme.S(14);
            _notesCard.Bounds = new Rectangle(Pad, y, contentW, nh);
            _notesTitle.Location = new Point(Theme.S(16), Theme.S(14));
            _table.Bounds = new Rectangle(Theme.S(16), Theme.S(40), contentW - Theme.S(32), tableH);
            y += nh + Theme.S(20);

            _host.AutoScrollMinSize = new Size(0, y);
        }

        private static Label FindCaption(CardPanel c)
        {
            // 0.5.36：不能再写 "Size < 9.5f" —— 字号整体上调后 FontSmall 正好是 9.5，
            // 这个判断会永远为 false，说明文字就再也定位不到了（表现为统计卡里的"可检索页面"
            // 一直停在初始位置）。改成与 FontSmall 的实际磅值比较。
            float small = Theme.FontSmall.SizeInPoints + 0.01f;
            for (int i = 0; i < c.Controls.Count; i++)
            {
                Label l = c.Controls[i] as Label;
                if (l != null && l.Font.SizeInPoints <= small) return l;
            }
            return null;
        }

        private static int Measure(string text, Font f, int width)
        {
            if (width < Theme.S(40)) width = Theme.S(40);
            Size s = TextRenderer.MeasureText(text == null ? " " : text, f,
                new Size(width, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            return Math.Max(Theme.S(18), s.Height);
        }

        public override void OnEnter()
        {
            RefreshStats();
        }

        public bool IsIndexing { get { return _indexing; } }

        // ---- 引擎状态 ----
        public void SetEngineUp(bool up)
        {
            _engineUp = up;
            int port = Ctx.Host != null ? Ctx.Host.EnginePort() : 8080;
            _engineHint.Text = up
                ? ("本机索引已就绪 · 端口 " + port)
                : "本机索引还没开启 · 点右侧按钮开启后即可检索笔记";
            _engineBtn.Text = up ? "停止引擎" : "启动引擎";
            _engineBtn.Primary = !up;
            if (!_indexing) _engineBtn.Enabled = true;
            _engineBtn.Invalidate();
            // 引擎起来后把"未启动/启动中"这类过期结论清掉，恢复成常态说明；
            // 索引进行中 / 刚跑完的结果不能被覆盖。
            if (!_indexing && IndexStatusIsTransient())
                _indexStatus.Text = up ? IndexIdleText : IndexDownText;

            // 引擎是异步起来的：页面初次进来时很可能还没就绪，那一次统计注定失败。
            // 等它真的就绪后补一次，否则"—"会一直挂到用户手动切页为止。
            if (up && !_lastReachable && !_indexing)
            {
                Task.Run(delegate
                {
                    Thread.Sleep(400);
                    try { RunOnUi(RefreshStats); } catch { }
                });
            }
            LayoutContent();
        }

        /// <summary>当前这行状态文字是不是"过渡态"（未开启 / 启动中 / 常态说明），是就可以被安全覆盖。</summary>
        private bool IndexStatusIsTransient()
        {
            string t = _indexStatus.Text;
            return t == IndexIdleText || t == IndexDownText || t == IndexStartingText || t == "未启动";
        }

        /// <summary>刚把引擎拉起来、还没通过健康检查时调用：界面必须立刻"动"起来。</summary>
        public void SetEngineStarting()
        {
            int port = Ctx.Host != null ? Ctx.Host.EnginePort() : 8080;
            _engineHint.Text = "正在启动本机索引（端口 " + port + "），第一次启动需要十几秒…";
            _engineBtn.Text = "正在启动…";
            _engineBtn.Primary = false;
            _engineBtn.Enabled = false;
            _engineBtn.Invalidate();
            if (!_indexing) _indexStatus.Text = IndexStartingText;
            LayoutContent();
        }

        // #14 启动 / 停止引擎（双态按钮）
        private void OnEngineClick()
        {
            if (_engineUp)
            {
                // ★ 0.5.33：索引进行中禁止停引擎。
                // 旧实现只看"引擎在不在"，不看"有没有在写库"：点一下停止 = TerminateProcess
                // 打断 SQLite 事务，noterag.db 可能损坏，用户的知识库直接没了且无备份。
                if (_indexing)
                {
                    Toast("正在索引，请先点「取消」再停止引擎");
                    return;
                }
                Ctx.Engine.Stop();
                Toast("引擎已停止");
                SetEngineUp(false);
                return;
            }

            try
            {
                // ★ 0.5.36：先把"正在启动"铺满界面（标题栏徽标 + 本页两处文字），再真正拉起进程。
                // 旧实现只改了本页一行小字，标题栏徽标依旧是"引擎未启动"，
                // 用户盯着的正是那个红点，于是以为没反应。
                if (Ctx.Host != null) Ctx.Host.SetEngineStarting();
                else SetEngineStarting();

                Ctx.Engine.Start();
                Task.Run(delegate
                {
                    bool ok = Ctx.Engine.WaitHealthy(60);
                    RunOnUi(delegate
                    {
                        _engineBtn.Enabled = true;
                        if (ok)
                        {
                            Toast("本机索引已就绪，可以开始提问了");
                        }
                        else
                        {
                            int port = Ctx.Host != null ? Ctx.Host.EnginePort() : 8080;
                            if (PortInUse(port))
                            {
                                _indexStatus.Text = "本机索引启动失败：端口 " + port + " 被占用";
                                Toast("端口 " + port + " 已被占用，请关闭占用程序后重试");
                            }
                            else if (!string.IsNullOrEmpty(Ctx.Engine.LastStartError))
                            {
                                // 引擎进程秒退时，EngineManager 会给出带退出码的具体原因。
                                // 有具体原因就不要用"超时"这种没有信息量的说法糊过去。
                                _indexStatus.Text = "本机索引启动失败";
                                Toast(Ctx.Engine.LastStartError +
                                    "请确认该目录存在且当前用户可写（重新运行安装包会自动修复）。");
                            }
                            else
                            {
                                _indexStatus.Text = "本机索引启动超时，请检查程序路径与端口";
                                Toast("本机索引启动超时，请检查程序路径与端口");
                            }
                        }
                        if (Ctx.Host != null) Ctx.Host.RefreshEngineState();
                        LayoutContent();
                    });
                });
            }
            catch (Exception ex)
            {
                _indexStatus.Text = "没找到本机索引程序：" + Ctx.Settings.EngineExePath +
                    "，请到「设置」页 → 高级设置 指定正确的程序路径";
                Toast(ex.Message);
                SetEngineUp(false);
            }
        }

        private static bool PortInUse(int port)
        {
            try
            {
                TcpListener l = new TcpListener(System.Net.IPAddress.Loopback, port);
                l.Start();
                l.Stop();
                return false;
            }
            catch { return true; }
        }

        // #16 打开笔记文件夹
        private void OnOpenFolder()
        {
            string dir = Ctx.Settings.OneNoteDataDir;
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
            {
                Toast("目录不存在：" + dir);
                return;
            }
            try
            {
                Process.Start("explorer.exe", "\"" + dir + "\"");
                Toast("已打开笔记文件夹：" + dir);
            }
            catch (Exception ex)
            {
                Toast("打开失败：" + ex.Message);
            }
        }

        // #15 一键索引
        public void StartIndex()
        {
            StartIndex(false);
        }

        // 重建索引：先确认再做，避免误点导致全量重嵌（78 篇大约几十秒，但依旧不该白跑）
        private void OnRebuildClick()
        {
            if (_indexing) return;
            DialogResult r = MessageBox.Show(
                "重建会把知识库里所有笔记重新解析一遍，刷新检索索引。\n" +
                "内容相同的笔记平时会被跳过，重建则会强制重走一次。\n\n继续？",
                "重建索引", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (r != DialogResult.OK) return;
            StartIndex(true);
        }

        public void StartIndex(bool forceRebuild)
        {
            if (_indexing) return;

            // Fresh installs default to local Qwen3-Embedding. If its runtime/model is not ready,
            // route through the guided downloader instead of reporting a misleading API-key error.
            if (Ctx.Settings.UseLocalEmbedding && !LocalEmbeddingSetup.IsPrepared(Ctx.Settings))
            {
                Ctx.Host.StartLocalEmbeddingSetupAndIndex();
                return;
            }

            if (!_engineUp)
            {
                Toast("本机索引还没开启，先点上方「启动引擎」");
                HighlightEngineButton();
                return;
            }
            if (!(Ctx.Settings.UseOllama || Ctx.Settings.UseLocalEmbedding ||
                  !string.IsNullOrEmpty(Ctx.Settings.LlmApiKey) ||
                  !string.IsNullOrEmpty(Ctx.Settings.EmbeddingApiKey)))
            {
                Toast("请先在设置页配置模型");
                return;
            }

            string dir = Ctx.Settings.OneNoteDataDir;
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
            {
                _indexStatus.Text = "笔记文件夹不存在：" + dir + "，请到「设置」页重新选择";
                Toast("笔记文件夹不存在，请到设置页重新选择");
                LayoutContent();
                return;
            }

            _indexing = true;
            _cts = new CancellationTokenSource();
            _indexStatus.Text = "正在扫描 OneNote 笔记本…";
            _progress.Value = 0;
            _btnIndex.Text = "索引中…";
            _btnIndex.Enabled = false;
            _btnRebuild.Enabled = false;
            _engineBtn.Enabled = false;
            LayoutContent();

            CancellationToken token = _cts.Token;
            IngestProgressHandler handler = delegate(IngestProgress p)
            {
                RunOnUi(delegate
                {
                    if (p.Percent >= 0) _progress.Value = p.Percent;
                    if (!string.IsNullOrEmpty(p.StageText)) _indexStatus.Text = p.StageText;
                });
            };

            Task.Run(delegate
            {
                try
                {
                    Ctx.Client.Login();

                    // ★ 0.5.34 前置自检：引擎有没有真的注册检索仓储。
                    // 没有注册时，引擎不会报任何错——解析、分块、状态全都是 completed，
                    // 只有"写索引"这一步被静默丢掉，结果是"文档都在、但永远搜不到"。
                    // 这种沉默失败必须在这里拦下来，否则用户只会看到 AI 说"没找到"。
                    EngineCapabilities caps = Ctx.Client.GetEngineCapabilities();
                    if (caps.Reachable && !caps.RetrievalConfigured)
                    {
                        RunOnUi(delegate
                        {
                            _indexStatus.Text = "引擎没有启用检索索引（检索引擎：" +
                                (string.IsNullOrEmpty(caps.VectorStoreEngine) ? "未知" : caps.VectorStoreEngine) +
                                "）。现在索引会显示成功，但对话页永远搜不到内容。请点上方「停止引擎」再「启动引擎」后重试。";
                            _progress.Value = 0;
                            EndIndexing();
                            LayoutContent();
                        });
                        return;
                    }

                    // ★ 0.5.34：索引之前先把 OneNote 导出成 Markdown 副本。
                    // 只做索引不做导出的话，用户新写的笔记永远进不来，而界面上一切正常
                    // （索引"成功"、页数不变）—— 这是最容易被误判成"插件坏了"的沉默失效。
                    // 导出失败不阻断：本次就用已有副本继续索引，并在结果里说清楚发生了什么。
                    RunOnUi(delegate { _indexStatus.Text = "正在从 OneNote 导出笔记副本…"; });
                    NoteExportResult exportResult = NoteExportService.Run(
                        Ctx.Settings.OneNoteDataDir,
                        delegate(string line)
                        {
                            if (string.IsNullOrWhiteSpace(line)) return;
                            RunOnUi(delegate { _indexStatus.Text = "正在从 OneNote 导出：" + line.Trim(); });
                        },
                        token);
                    if (token.IsCancellationRequested)
                    {
                        RunOnUi(delegate { _indexStatus.Text = "索引已取消"; _progress.Value = 0; EndIndexing(); });
                        return;
                    }

                    // 缺陷 D：先把 chat/embedding 模型登记好，拿到 embedding 模型 id 再建库绑定。
                    string embModelId = Ctx.Client.EnsureEmbeddingModel();
                    // ★ 0.5.33：库必须与嵌入模型一致。换了模型会新建一个库，
                    // 旧库原样保留（绝不把新向量写进旧向量空间，那会让检索永久为空）。
                    bool created;
                    string kbId = Ctx.Client.EnsureKnowledgeBaseEx(
                        Ctx.Settings.KnowledgeBaseName, embModelId, Ctx.Settings.EmbeddingModel, out created);
                    Ctx.State.KnowledgeBaseId = kbId;
                    Ctx.State.Save();

                    Ctx.Ingest.ForceRebuild = forceRebuild;
                    IngestResult r;
                    try { r = Ctx.Ingest.IngestDirectory(dir, kbId, handler, token); }
                    finally { Ctx.Ingest.ForceRebuild = false; }

                    RunOnUi(delegate { OnIndexDone(r, dir, exportResult); });
                }
                catch (Exception ex)
                {
                    RunOnUi(delegate
                    {
                        _indexStatus.Text = "索引失败：" + ex.Message;
                        _progress.Value = 0;
                        EndIndexing();
                    });
                }
            });
        }

        private void OnIndexDone(IngestResult r, string dir, NoteExportResult export)
        {
            // 导出环节的结论单独一行放在最前面：它决定了"这次索引的到底是不是最新笔记"，
            // 比新增/跳过这些数字重要得多。导出没做成时必须明说，不能让用户以为已同步。
            string exportNote = "";
            if (export != null && export.Attempted && !export.Ok) exportNote = export.Message + "\n";

            if (r.Cancelled)
            {
                _indexStatus.Text = exportNote + "索引已取消";
                _progress.Value = 0;
            }
            else if (r.Total == 0)
            {
                _progress.Value = 100;
                _indexStatus.Text = exportNote + "索引完成：没有发现可索引的笔记（0 篇）";
                Toast("没有发现可索引的笔记，请检查笔记文件夹");
            }
            else
            {
                _progress.Value = 100;
                int secs = (int)Math.Round(r.Seconds);
                string txt = "索引完成：新增 " + r.Added + " 篇，更新 " + r.Updated + " 篇，重试 " + r.Retried + " 篇，跳过未变化 " + r.Skipped + " 篇，共 " + r.Total + " 篇（用时 " + secs + " 秒）";
                if (r.Failures != null && r.Failures.Count > 0)
                {
                    txt += "。失败 " + r.Failures.Count + " 个：";
                    int n = r.Failures.Count < 10 ? r.Failures.Count : 10;
                    for (int i = 0; i < n; i++) txt += r.Failures[i].FileName + "（" + r.Failures[i].Reason + "）";
                }
                _indexStatus.Text = exportNote + txt;
                Toast("索引完成，新增 " + r.Added + " 篇，更新 " + r.Updated + " 篇，重试 " + r.Retried + " 篇");

                Ctx.State.LastIndexTime = DateTime.Now;
                Ctx.State.Save();
            }

            EndIndexing();
            RefreshStats();
        }

        private void EndIndexing()
        {
            _indexing = false;
            _btnIndex.Text = "再次索引";
            _btnIndex.Enabled = true;
            _btnRebuild.Enabled = true;
            _engineBtn.Enabled = true;
            if (_cts != null) { _cts.Dispose(); _cts = null; }
            LayoutContent();
        }

        public void CancelIndex()
        {
            if (_cts != null)
            {
                try { _cts.Cancel(); } catch { }
            }
        }

        private void HighlightEngineButton()
        {
            _engineBtn.Primary = true;
            _engineBtn.Invalidate();
            _engineBtn.Focus();
        }

        // ---- 统计 ----
        public void RefreshStats()
        {
            string dir = Ctx.Settings.OneNoteDataDir;
            Task.Run(delegate
            {
                KnowledgeStatsResult r;
                // 优先用 state 里记录的实际库 id（换嵌入模型后会新建库），否则按名字找
                string target = string.IsNullOrEmpty(Ctx.State.KnowledgeBaseId)
                    ? Ctx.Settings.KnowledgeBaseName : Ctx.State.KnowledgeBaseId;
                try
                {
                    // ★ 0.5.34：统计是只读请求，但它同样需要 token。
                    // 旧实现不在登录状态下调用，引擎返回 401，被吞成"没有知识库"，
                    // 界面于是显示"—"和一堆"未确认"——用户只会以为引擎坏了。
                    Ctx.Client.EnsureLogin();
                    string embModelId = Ctx.Client.FindEmbeddingModelId();
                    r = Ctx.Stats.Compute(dir, target, Ctx.Client, Ctx.Settings.KnowledgeBaseName, embModelId);
                }
                catch (Exception ex)
                {
                    r = new KnowledgeStatsResult();
                    r.Hint = "读取知识库状态失败：" + ex.Message;
                }
                RunOnUi(delegate
                {
                    ApplyStats(r);
                    // ★ 0.5.35：引擎是异步起来的，页面初次进来时那一次统计多半打空
                    // （引擎还没开始监听 / 还没登录）。只试一次就会留下永久的"—"和
                    // 对话页那句"正在读取索引状态…"。这里有限次重试，成功后清零。
                    if (r.EngineReachable) { _statsAttempts = 0; return; }
                    // 不看 _engineUp：它只在状态"变化时"回调一次，引擎慢启动时那次回调
                    // 早于就绪，重试链就断了，界面会永久停在"正在读取…"。
                    if (_indexing || _statsAttempts >= 8) return;
                    _statsAttempts++;
                    Task.Run(delegate
                    {
                        Thread.Sleep(1500);
                        try { RunOnUi(RefreshStats); } catch { }
                    });
                });
            });
        }

        private void ApplyStats(KnowledgeStatsResult r)
        {
            // ★ 0.5.33：只显示引擎确认过的数字。
            // 取不到引擎数据时显示 "—"，而不是拿本地 .md 个数冒充"已索引"。
            // 有失败时显示 "可检索/总数"（如 71/78），让"文件在、但没解析成功"一眼可见。
            _lastReachable = r.EngineReachable;
            if (!r.EngineReachable)
            {
                // 读不到数字时三个数字**一起**是"—"。
                // 旧实现只把"可检索页面"置空，"笔记本"仍显示 0 —— 0 是一个"测出来的结论"，
                // 而这里其实什么都没测到，两个数字放一起自相矛盾。
                _statPagesValue.Text = "—";
                _statNotesValue.Text = "—";
            }
            else
            {
                _statPagesValue.Text = r.FailedDocs > 0 ? r.IndexedDocs + "/" + r.EngineDocs : r.IndexedDocs.ToString();
                _statNotesValue.Text = r.Notebooks.ToString();
            }
            _statTimeValue.Text = KnowledgeStats.FormatTime(r.LastIndex);
            _table.Rows = r.Items;
            _table.Invalidate();

            // 数字为什么是"—"要说清楚。只给一个横杠等于把问题留给用户猜。
            // ★ 0.5.36：但别把 "无法登录本地引擎（HTTP 0）" 这种底层措辞直接丢给用户。
            // 引擎没开是**最常见**的情况，绝大多数人看到的就是它 —— 直接告诉他怎么办。
            bool showHint = !r.EngineReachable && !_engineUp
                ? true
                : !string.IsNullOrEmpty(r.Hint);
            _statsHint.Visible = showHint;
            if (!r.EngineReachable && !_engineUp)
                _statsHint.Text = "本机索引还没开启，所以读不到这些数字；开启后会自动重新读取。";
            else
                _statsHint.Text = showHint ? r.Hint : "";
            _statsHint.ForeColor = Theme.Text2;

            // -1 让对话空态显示 "…"，避免"0 篇笔记已建好索引"这种未经验证的陈述
            Ctx.NoteCount = r.EngineReachable ? r.Pages : -1;
            Ctx.NoteCountHint = r.EngineReachable ? "" : (r.Hint ?? "");

            // 引擎没注册检索引擎 = 索引写不进去。这时"页面数"再漂亮也搜不到，
            // 必须在用户眼前说清楚，否则他只会觉得"AI 瞎了"。
            if (r.EngineReachable && !r.RetrievalConfigured && !_indexing)
                _indexStatus.Text = "引擎没有启用检索索引：文件会显示入库成功，但对话页永远搜不到正文。请点上方「停止引擎」再「启动引擎」后重建索引。";

            if (Ctx.Host != null) Ctx.Host.RefreshChatEmpty();
            LayoutContent();
        }

        // 已收录笔记表（自绘）
        private class NotesTable : Control
        {
            private static int RowH { get { return Theme.S(36); } }
            private static int HeadH { get { return Theme.S(30); } }

            public List<KbNotebook> Rows = new List<KbNotebook>();

            public NotesTable()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                         ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Theme.Surface;
                Font = Theme.FontSecondary;
            }

            public static int HeightFor(int rows)
            {
                return HeadH + (rows <= 0 ? 1 : rows) * RowH + Theme.S(6);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(BackColor);
                if (Width <= 0) return;

                int c1 = (int)(Width * 0.40);
                int c2 = (int)(Width * 0.18);
                int c3 = (int)(Width * 0.18);

                using (Pen pen = new Pen(Theme.Line, Theme.LineW)) g.DrawLine(pen, 0, HeadH - 1, Width, HeadH - 1);
                TextRenderer.DrawText(g, "笔记本", Font, new Rectangle(0, 0, c1, HeadH), Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                TextRenderer.DrawText(g, "页面数", Font, new Rectangle(c1, 0, c2, HeadH), Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                TextRenderer.DrawText(g, "状态", Font, new Rectangle(c1 + c2, 0, c3, HeadH), Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                TextRenderer.DrawText(g, "更新时间", Font, new Rectangle(c1 + c2 + c3, 0, Width - c1 - c2 - c3, HeadH), Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);

                if (Rows == null || Rows.Count == 0)
                {
                    TextRenderer.DrawText(g, "暂无收录", Font, new Rectangle(0, HeadH, Width, RowH), Theme.Text3, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    return;
                }

                for (int i = 0; i < Rows.Count; i++)
                {
                    KbNotebook nb = Rows[i];
                    int y = HeadH + i * RowH;
                    TextRenderer.DrawText(g, nb.Name, Font, new Rectangle(0, y, c1, RowH), Theme.Text, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    TextRenderer.DrawText(g, nb.Pages.ToString(), Font, new Rectangle(c1, y, c2, RowH), Theme.Text, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    DrawBadge(g, nb.Status, c1 + c2, y, RowH);
                    TextRenderer.DrawText(g, nb.Updated, Font, new Rectangle(c1 + c2 + c3, y, Width - c1 - c2 - c3, RowH), Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    using (Pen pen = new Pen(Theme.Line, Theme.LineW)) g.DrawLine(pen, 0, y + RowH - 1, Width, y + RowH - 1);
                }
            }

            private void DrawBadge(Graphics g, string status, int x, int y, int rowH)
            {
                bool ok = status == "已索引";
                // 状态未知时画一个中性的"—"。旧版画的是橙色"未确认"×4 行，
                // 页面上方那行说明已经把整体情况讲清楚了，这里再铺满警示色只是噪音。
                if (string.IsNullOrEmpty(status))
                {
                    TextRenderer.DrawText(g, "—", Font, new Rectangle(x, y, Theme.S(40), rowH),
                        Theme.Text2, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
                    return;
                }
                string txt = status;
                Color bg = ok ? Theme.OkSoft : Theme.WarnSoft;
                Color fg = ok ? Theme.Ok : Theme.Warn;
                Size ts = TextRenderer.MeasureText(txt, Theme.FontSmall, new Size(int.MaxValue, int.MaxValue),
                    TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                // 0.5.36：18 → 22 高、左右各多 2px。9.5pt 中文塞进 18px 的胶囊里会贴边。
                int w = ts.Width + Theme.S(22);
                int h = Theme.S(22);
                int by = y + (rowH - h) / 2;
                using (GraphicsPath p = Shape.Pill(new Rectangle(x, by, w, h)))
                using (SolidBrush b = new SolidBrush(bg)) g.FillPath(b, p);
                TextRenderer.DrawText(g, txt, Theme.FontSmall, new Rectangle(x, by, w, h), fg,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
        }
    }
}
