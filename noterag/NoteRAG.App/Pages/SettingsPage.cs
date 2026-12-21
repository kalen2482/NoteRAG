using System;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using NoteRAG.App.Ui;

namespace NoteRAG.App.Pages
{
    /// <summary>设置页：AI 模型 / 我的笔记 / 高级设置（折叠）/ 测试连接 / 取消-保存。</summary>
    public class SettingsPage : PageBase
    {
        private Panel _scroll;
        private Panel _foot;

        private Label _hdr1, _hdr2;
        private Panel _line1, _line2;

        private Label _lblBase, _lblKey, _lblModel, _lblDataDir, _lblKbName;
        private Label _tipBase, _tipKey, _tipDataDir, _tipKbName;
        private Label _errKey;   // 访问密钥为空时的行内红色必填提示

        private RoundedField _fieldBase, _fieldKey, _fieldDataDir, _fieldKbName;
        private TextBox _base, _key, _dataDir, _kbName;
        private ComboBox _chatModel;
        private RoundedButton _btnKey, _btnTest, _btnChoose;

        private CollapsiblePanel _adv;
        private Label _lblEnginePath, _lblEmbed, _lblOllama;
        private Label _lblEmbedBase, _lblEmbedKey, _lblEmbedDim, _tipEmbedDim;
        private RoundedField _fieldEnginePath, _fieldEmbed, _fieldOllama;
        private RoundedField _fieldEmbedBase, _fieldEmbedKey, _fieldEmbedDim;
        private TextBox _enginePath, _embed, _ollama;
        private TextBox _embedBase, _embedKey, _embedDim;
        private CheckBox _chkOllama;
        private CheckBox _chkLocalEmbed;
        private CheckBox _chkAutoOpenOneNote;
        private CheckBox _chkMdHotkeys;
        private CheckBox _chkLiveMd;
        private Label _lblMdShortcutHint;
        private ComboBox _localEmbedPreset;
        private Label _lblLocalEmbedState;

        private RoundedButton _btnCancel, _btnSave;

        private bool _loaded;

        public SettingsPage(AppContext ctx) : base(ctx)
        {
            BuildUi();
        }

        private void BuildUi()
        {
            _scroll = new Panel();
            _scroll.Dock = DockStyle.Fill;
            _scroll.BackColor = Theme.Surface;
            _scroll.AutoScroll = true;
            _scroll.Resize += delegate { LayoutForm(); };
            Controls.Add(_scroll);

            _foot = new Panel();
            _foot.Dock = DockStyle.Bottom;
            _foot.Height = Theme.S(58);
            _foot.BackColor = Theme.Surface;
            _foot.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(Theme.Line, Theme.LineW))
                    e.Graphics.DrawLine(p, 0, 0, _foot.ClientSize.Width, 0);
            };
            _foot.Resize += delegate { LayoutFooter(); };
            Controls.Add(_foot);

            // ---- AI 模型 ----
            _hdr1 = MakeHeader("AI 模型");
            _line1 = MakeLine();
            _scroll.Controls.Add(_hdr1);
            _scroll.Controls.Add(_line1);

            _lblBase = MakeLabel("服务地址");
            _fieldBase = MakeField(out _base, false);
            _tipBase = MakeTip("你用的模型服务商提供的地址，保持默认即可。");
            _scroll.Controls.Add(_lblBase); _scroll.Controls.Add(_fieldBase); _scroll.Controls.Add(_tipBase);

            _lblKey = MakeLabel("访问密钥");
            _fieldKey = MakeField(out _key, true);
            _btnKey = new RoundedButton();
            _btnKey.Primary = false;
            _btnKey.Text = "显示";
            _btnKey.Click += delegate { ToggleKeyVisibility(); };
            _scroll.Controls.Add(_lblKey); _scroll.Controls.Add(_fieldKey); _scroll.Controls.Add(_btnKey);
            // 原文是"只保存在这台电脑上，不会上传到任何地方。"（v0.5.10 改）。
            // 密钥确实只存在本机、只由本程序使用，但它本来就要作为凭证发给模型服务 ——
            // "不会上传到任何地方"读起来像"永远不离开本机"，不准确。改成说清楚"发给谁"。
            _tipKey = MakeTip("只保存在这台电脑上，仅发送给你自己配置的模型服务。");
            _scroll.Controls.Add(_tipKey);

            // 访问密钥行内必填提示（红色，字段为空且未启用 Ollama 时显示）
            _errKey = new Label();
            _errKey.Text = "必填：没有密钥无法回答";
            _errKey.Font = Theme.FontSmall;
            _errKey.ForeColor = Theme.Danger;
            _errKey.AutoSize = false;
            _errKey.Height = Theme.S(22);
            _errKey.Visible = false;
            _scroll.Controls.Add(_errKey);
            _key.TextChanged += delegate { UpdateKeyRequired(); };

            _lblModel = MakeLabel("使用哪个模型回答");
            _chatModel = new ComboBox();
            // ComboBox 是原生控件：磅值会被按 96dpi 换算，必须给像素字号，否则它比旁边的字小一圈。
            _chatModel.Font = Theme.NativePt(11.5, FontStyle.Regular);
            _chatModel.DropDownStyle = ComboBoxStyle.DropDown;
            // 拉满整个表单宽度会得到一个"巨长空框 + 一个小箭头"的怪样子，固定成够放模型名的宽度。
            _chatModel.FlatStyle = FlatStyle.Standard;
            // Keep the combo-box text equal to the provider model ID: it is persisted
            // and sent verbatim to both the connection probe and chat API.
            _chatModel.Items.Add("deepseek-flash");
            _chatModel.Items.Add("deepseek-v4-pro");
            _scroll.Controls.Add(_lblModel); _scroll.Controls.Add(_chatModel);

            _btnTest = new RoundedButton();
            _btnTest.Primary = false;
            _btnTest.Text = "测试连接";
            _btnTest.Click += delegate { OnTest(); };
            _scroll.Controls.Add(_btnTest);

            // ---- 我的笔记 ----
            _hdr2 = MakeHeader("我的笔记");
            _line2 = MakeLine();
            _scroll.Controls.Add(_hdr2);
            _scroll.Controls.Add(_line2);

            _lblDataDir = MakeLabel("OneNote 笔记文件夹");
            _fieldDataDir = MakeField(out _dataDir, false);
            _btnChoose = new RoundedButton();
            _btnChoose.Primary = false;
            _btnChoose.Text = "选择";
            _btnChoose.Click += delegate { OnChoose(); };
            _scroll.Controls.Add(_lblDataDir); _scroll.Controls.Add(_fieldDataDir); _scroll.Controls.Add(_btnChoose);
            _tipDataDir = MakeTip("笔记副本的存放位置。点「一键索引」时会先把 OneNote 笔记导出到这里，再建立索引。");
            _scroll.Controls.Add(_tipDataDir);

            _lblKbName = MakeLabel("知识库名称");
            _fieldKbName = MakeField(out _kbName, false);
            _scroll.Controls.Add(_lblKbName); _scroll.Controls.Add(_fieldKbName);
            _tipKbName = MakeTip("只是给这个知识库起个名字，随手填一个就行。");
            _scroll.Controls.Add(_tipKbName);

            // ---- 高级设置（折叠）----
            _adv = new CollapsiblePanel();
            _adv.HeaderText = "高级设置（一般不用改）";
            _adv.ExpandedChanged += delegate { LayoutForm(); };
            _scroll.Controls.Add(_adv);

            _lblEnginePath = MakeLabel("引擎程序路径");
            _fieldEnginePath = MakeField(out _enginePath, false);
            _adv.Content.Controls.Add(_lblEnginePath); _adv.Content.Controls.Add(_fieldEnginePath);

            _lblEmbed = MakeLabel("检索用的向量模型");
            _fieldEmbed = MakeField(out _embed, false);
            _adv.Content.Controls.Add(_lblEmbed); _adv.Content.Controls.Add(_fieldEmbed);

            // ★ 0.5.34：把"用本机嵌入还是云端嵌入"变成看得见、改得动的开关。
            // 旧实现里这件事是**隐式推导**的（嵌入服务地址留空 = 用本机），
            // 用户根本不知道自己在用哪种、也不知道本机模型是否就绪；
            // 而"嵌入模型换了但知识库没换"正是检索永远为空的经典成因。
            _chkLocalEmbed = new CheckBox();
            _chkLocalEmbed.Text = "用本机内置的向量模型（推荐，笔记不出本机）";
            _chkLocalEmbed.Font = Theme.FontSecondary;
            _chkLocalEmbed.ForeColor = Theme.Text2;
            _chkLocalEmbed.AutoSize = false;
            _chkLocalEmbed.CheckedChanged += delegate { ApplyEmbedMode(); };
            _adv.Content.Controls.Add(_chkLocalEmbed);

            _localEmbedPreset = new ComboBox();
            _localEmbedPreset.Font = Theme.NativePt(9.5, FontStyle.Regular);
            _localEmbedPreset.DropDownStyle = ComboBoxStyle.DropDownList;
            _localEmbedPreset.Items.Add("BGE-Base-zh-v1.5（内置离线 · 推荐）");
            _localEmbedPreset.Items.Add("Qwen3-Embedding-0.6B（高精度 · 需下载）");
            _localEmbedPreset.SelectedIndex = 0;
            _localEmbedPreset.SelectedIndexChanged += delegate
            {
                if (!_chkLocalEmbed.Checked) return;
                if (_localEmbedPreset.SelectedIndex == 1)
                {
                    _embed.Text = LocalEmbeddingSetup.QwenModelName;
                    _embedDim.Text = LocalEmbeddingSetup.QwenDimension.ToString();
                }
                else
                {
                    _embed.Text = LocalEmbeddingSetup.DefaultBundledModelName;
                    _embedDim.Text = LocalEmbeddingSetup.DefaultBundledDimension.ToString();
                }
                ApplyEmbedMode();
            };
            _adv.Content.Controls.Add(_localEmbedPreset);

            _lblLocalEmbedState = new Label();
            _lblLocalEmbedState.Font = Theme.FontSmall;
            _lblLocalEmbedState.ForeColor = Theme.Text3;
            _lblLocalEmbedState.AutoSize = false;
            _adv.Content.Controls.Add(_lblLocalEmbedState);

            _lblEmbedBase = MakeLabel("嵌入服务地址");
            _fieldEmbedBase = MakeField(out _embedBase, false);
            _adv.Content.Controls.Add(_lblEmbedBase); _adv.Content.Controls.Add(_fieldEmbedBase);

            _lblEmbedKey = MakeLabel("嵌入服务密钥");
            _fieldEmbedKey = MakeField(out _embedKey, true);
            _adv.Content.Controls.Add(_lblEmbedKey); _adv.Content.Controls.Add(_fieldEmbedKey);

            _lblEmbedDim = MakeLabel("向量维度");
            _fieldEmbedDim = MakeField(out _embedDim, false);
            _tipEmbedDim = MakeTip("改维度后需重新灌库");
            _tipEmbedDim.TextAlign = ContentAlignment.MiddleLeft;
            _adv.Content.Controls.Add(_lblEmbedDim); _adv.Content.Controls.Add(_fieldEmbedDim);
            _adv.Content.Controls.Add(_tipEmbedDim);

            _chkOllama = new CheckBox();
            _chkOllama.Text = "改用本机 Ollama，完全离线（忽略上面的云端模型）";
            _chkOllama.Font = Theme.FontSecondary;
            _chkOllama.ForeColor = Theme.Text2;
            _chkOllama.AutoSize = false;
            _chkOllama.CheckedChanged += delegate
            {
                SetApiEnabled(!_chkOllama.Checked);
                ApplyEmbedMode();
                LayoutForm();
            };
            _adv.Content.Controls.Add(_chkOllama);

            _lblOllama = MakeLabel("本机 Ollama 地址");
            _fieldOllama = MakeField(out _ollama, false);
            _adv.Content.Controls.Add(_lblOllama); _adv.Content.Controls.Add(_fieldOllama);

            _chkAutoOpenOneNote = new CheckBox();
            _chkAutoOpenOneNote.Text = "启动 NoteRAG 时自动打开 OneNote 并贴边对齐";
            _chkAutoOpenOneNote.Font = Theme.FontSecondary;
            _chkAutoOpenOneNote.ForeColor = Theme.Text2;
            _chkAutoOpenOneNote.AutoSize = false;
            _adv.Content.Controls.Add(_chkAutoOpenOneNote);

            _chkMdHotkeys = new CheckBox();
            _chkMdHotkeys.Text = "启用 OneNote 内 Markdown 增强快捷键（仅 OneNote 前台生效）";
            _chkMdHotkeys.Font = Theme.FontSecondary;
            _chkMdHotkeys.ForeColor = Theme.Text2;
            _chkMdHotkeys.AutoSize = false;
            _adv.Content.Controls.Add(_chkMdHotkeys);

            _chkLiveMd = new CheckBox();
            _chkLiveMd.Text = "输入 Markdown 按回车自动转为原生排版（# 标题 / - 列表 / > 引用 / ```代码）";
            _chkLiveMd.Font = Theme.FontSecondary;
            _chkLiveMd.ForeColor = Theme.Text2;
            _chkLiveMd.AutoSize = false;
            _adv.Content.Controls.Add(_chkLiveMd);

            _lblMdShortcutHint = MakeTip("快捷键：Ctrl+Shift+V 粘贴 MD · Ctrl+Shift+M 转换选区 · Ctrl+Shift+C 复制为 MD · Alt+/ 插入块");
            _adv.Content.Controls.Add(_lblMdShortcutHint);

            // ---- 底部按钮 ----
            _btnCancel = new RoundedButton();
            _btnCancel.Primary = false;
            _btnCancel.Text = "取消";
            _btnCancel.Click += delegate { OnCancel(); };
            _foot.Controls.Add(_btnCancel);

            _btnSave = new RoundedButton();
            _btnSave.Primary = true;
            _btnSave.Text = "保存";
            _btnSave.Click += delegate { OnSave(); };
            _foot.Controls.Add(_btnSave);

            LayoutForm();
            LayoutFooter();
        }

        private Label MakeHeader(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = Theme.FontBodyBold;
            l.ForeColor = Theme.Text;
            l.AutoSize = true;
            return l;
        }

        private Panel MakeLine()
        {
            Panel p = new Panel();
            p.Height = Theme.S(1);
            p.BackColor = Theme.Line;
            return p;
        }

        private Label MakeLabel(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = Theme.FontSmall;
            l.ForeColor = Theme.Text2;
            // ★ 0.5.34：AutoSize 必须为 true。
            // 旧实现是 AutoSize=false 且没给 Width —— 标签宽度取默认 100px，
            // 在高 DPI 下换算后只够放四个字，于是"使用哪个模型回答"被截成"使用哪个模"。
            l.AutoSize = true;
            return l;
        }

        private Label MakeTip(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = Theme.FontSmall;
            l.ForeColor = Theme.Text3;
            l.AutoSize = false;
            // 0.5.36：18 → 22。9.5pt 的文字在 18px 高的框里会被裁掉一个字的上下缘。
            l.Height = Theme.S(22);
            return l;
        }

        private RoundedField MakeField(out TextBox inner, bool password)
        {
            RoundedField f = new RoundedField();
            f.Height = Theme.S(38);
            TextBox t = new TextBox();
            // 原生 TextBox 用像素字号（磅值会被 96dpi 换算成更小的字）。
            t.Font = Theme.NativePt(11.5, FontStyle.Regular);
            t.UseSystemPasswordChar = password;
            f.Inner = t;
            f.Controls.Add(t);
            inner = t;
            return f;
        }

        // ---- 布局 ----
        //
        // ★ 0.5.36：所有纵向间距跟着字号一起上调。
        // 字号从 8.25/9.75/10.5 抬到 9.5/10.5/11.5 之后，原来"20px 行高 + 18px 说明行"的
        // 节奏会把文字压在一起（标签贴着输入框上沿、说明贴着上一层）。这里统一成：
        //   标签行 24 / 输入框 38 / 说明行 22。
        private void LayoutForm()
        {
            if (_hdr1 == null) return;
            int x = Theme.S(22);
            int formW = Math.Min(Theme.S(560), _scroll.ClientSize.Width - Theme.S(44));
            if (formW < Theme.S(320)) formW = Theme.S(320);
            int y = Theme.S(20);

            _hdr1.Location = new Point(x, y); y += Theme.S(30);
            _line1.Bounds = new Rectangle(x, y, formW, Theme.S(1)); y += Theme.S(16);

            y = PlaceField(x, formW, y, _lblBase, _fieldBase, _tipBase);

            // 密钥行（输入框 + 显示按钮）
            _lblKey.Location = new Point(x, y); y += Theme.S(24);
            int btnW = Theme.S(68);
            _fieldKey.Bounds = new Rectangle(x, y, formW - btnW - Theme.S(8), Theme.S(38)); _fieldKey.LayoutInner();
            _btnKey.Bounds = new Rectangle(x + formW - btnW, y, btnW, Theme.S(38));
            y += Theme.S(38) + Theme.S(6);
            if (_errKey != null && _errKey.Visible) { _errKey.Bounds = new Rectangle(x, y, formW, Theme.S(22)); y += Theme.S(22); }
            _tipKey.Bounds = new Rectangle(x, y, formW, Theme.S(22)); y += Theme.S(22) + Theme.S(12);

            // 模型行
            _lblModel.Location = new Point(x, y); y += Theme.S(24);
            _chatModel.Bounds = new Rectangle(x, y, Math.Min(formW, Theme.S(280)), Theme.S(32)); y += Theme.S(32) + Theme.S(14);

            _btnTest.Bounds = new Rectangle(x, y, Theme.S(104), Theme.S(36)); y += Theme.S(36) + Theme.S(28);

            // 我的笔记
            _hdr2.Location = new Point(x, y); y += Theme.S(30);
            _line2.Bounds = new Rectangle(x, y, formW, Theme.S(1)); y += Theme.S(16);

            _lblDataDir.Location = new Point(x, y); y += Theme.S(24);
            _fieldDataDir.Bounds = new Rectangle(x, y, formW - btnW - Theme.S(8), Theme.S(38)); _fieldDataDir.LayoutInner();
            _btnChoose.Bounds = new Rectangle(x + formW - btnW, y, btnW, Theme.S(38));
            y += Theme.S(38) + Theme.S(6);
            _tipDataDir.Bounds = new Rectangle(x, y, formW, Theme.S(22)); y += Theme.S(22) + Theme.S(12);

            y = PlaceField(x, formW, y, _lblKbName, _fieldKbName, _tipKbName);
            y += Theme.S(10);

            // 高级设置
            LayoutAdvanced(formW);
            _adv.Bounds = new Rectangle(x, y, formW, _adv.Height);
            y += _adv.Height + Theme.S(20);

            _scroll.AutoScrollMinSize = new Size(0, y);
        }

        private int PlaceField(int x, int w, int y, Label lbl, RoundedField field, Label tip)
        {
            lbl.Location = new Point(x, y); y += Theme.S(24);
            field.Bounds = new Rectangle(x, y, w, Theme.S(38)); field.LayoutInner();
            y += Theme.S(38) + Theme.S(6);
            if (tip != null) { tip.Bounds = new Rectangle(x, y, w, Theme.S(22)); y += Theme.S(22) + Theme.S(12); }
            return y;
        }

        private void LayoutAdvanced(int formW)
        {
            int cw = formW - Theme.S(2);
            int ix = Theme.S(14);
            int iw = cw - ix * 2;
            if (iw < Theme.S(120)) iw = Theme.S(120);

            int y = Theme.S(14);

            _lblEnginePath.Location = new Point(ix, y); y += Theme.S(24);
            _fieldEnginePath.Bounds = new Rectangle(ix, y, iw, Theme.S(38)); _fieldEnginePath.LayoutInner(); y += Theme.S(38) + Theme.S(12);

            _lblEmbed.Location = new Point(ix, y); y += Theme.S(24);
            _fieldEmbed.Bounds = new Rectangle(ix, y, iw, Theme.S(38)); _fieldEmbed.LayoutInner(); y += Theme.S(38) + Theme.S(12);

            _chkLocalEmbed.Bounds = new Rectangle(ix, y, iw, Theme.S(26)); y += Theme.S(26) + Theme.S(4);
            _localEmbedPreset.Bounds = new Rectangle(ix + Theme.S(20), y, iw - Theme.S(20), Theme.S(30)); y += Theme.S(34);
            _lblLocalEmbedState.Bounds = new Rectangle(ix + Theme.S(20), y, iw - Theme.S(20), Theme.S(22)); y += Theme.S(22) + Theme.S(10);

            _lblEmbedBase.Location = new Point(ix, y); y += Theme.S(24);
            _fieldEmbedBase.Bounds = new Rectangle(ix, y, iw, Theme.S(38)); _fieldEmbedBase.LayoutInner(); y += Theme.S(38) + Theme.S(12);

            _lblEmbedKey.Location = new Point(ix, y); y += Theme.S(24);
            _fieldEmbedKey.Bounds = new Rectangle(ix, y, iw, Theme.S(38)); _fieldEmbedKey.LayoutInner(); y += Theme.S(38) + Theme.S(12);

            _lblEmbedDim.Location = new Point(ix, y); y += Theme.S(24);
            _fieldEmbedDim.Bounds = new Rectangle(ix, y, Theme.S(120), Theme.S(38)); _fieldEmbedDim.LayoutInner();
            _tipEmbedDim.Bounds = new Rectangle(ix + Theme.S(128), y + Theme.S(8), iw - Theme.S(128), Theme.S(22));
            y += Theme.S(38) + Theme.S(12);

            _chkOllama.Bounds = new Rectangle(ix, y, iw, Theme.S(26)); y += Theme.S(26) + Theme.S(10);

            _lblOllama.Location = new Point(ix, y); y += Theme.S(24);
            _fieldOllama.Bounds = new Rectangle(ix, y, iw, Theme.S(38)); _fieldOllama.LayoutInner(); y += Theme.S(38) + Theme.S(12);

            _chkAutoOpenOneNote.Bounds = new Rectangle(ix, y, iw, Theme.S(26)); y += Theme.S(28);
            _chkMdHotkeys.Bounds = new Rectangle(ix, y, iw, Theme.S(26)); y += Theme.S(28);
            _chkLiveMd.Bounds = new Rectangle(ix + Theme.S(18), y, iw - Theme.S(18), Theme.S(26)); y += Theme.S(26);
            _lblMdShortcutHint.Bounds = new Rectangle(ix + Theme.S(18), y, iw - Theme.S(18), Theme.S(36)); y += Theme.S(40);

            _adv.ContentHeight = y;
        }

        private void LayoutFooter()
        {
            if (_btnSave == null || _btnCancel == null) return;
            int w = _foot.ClientSize.Width;
            _btnSave.Bounds = new Rectangle(w - Theme.S(22) - Theme.S(104), Theme.S(11), Theme.S(104), Theme.S(36));
            _btnCancel.Bounds = new Rectangle(w - Theme.S(22) - Theme.S(104) - Theme.S(10) - Theme.S(104),
                Theme.S(11), Theme.S(104), Theme.S(36));
        }

        // ---- 状态回填 ----
        public override void OnEnter()
        {
            if (!_loaded)
            {
                ApplyToForm();
                _loaded = true;
            }
        }

        private void ApplyToForm()
        {
            AppSettings s = Ctx.Settings;
            _base.Text = s.LlmApiBase;
            _key.Text = s.LlmApiKey;
            _chatModel.Text = s.ChatModel;
            _dataDir.Text = s.OneNoteDataDir;
            _kbName.Text = s.KnowledgeBaseName;
            _enginePath.Text = s.EngineExePath;
            _embed.Text = s.EmbeddingModel;
            _embedBase.Text = s.EmbeddingApiBase;
            _embedKey.Text = s.EmbeddingApiKey;
            _embedDim.Text = s.EmbeddingDimension.ToString();
            _chkOllama.Checked = s.UseOllama;
            _ollama.Text = s.OllamaBaseUrl;
            _chkLocalEmbed.Checked = s.UseLocalEmbedding;
            if (_chkAutoOpenOneNote != null) _chkAutoOpenOneNote.Checked = s.AutoOpenOneNote;
            if (_chkMdHotkeys != null) _chkMdHotkeys.Checked = s.EnableMarkdownHotkeys;
            if (_chkLiveMd != null) _chkLiveMd.Checked = s.EnableLiveMarkdown;
            if (_localEmbedPreset != null)
                _localEmbedPreset.SelectedIndex = LocalEmbeddingSetup.IsQwenSelected(s) ? 1 : 0;
            SetApiEnabled(!s.UseOllama);
            ApplyEmbedMode();
        }

        /// <summary>
        /// 本机嵌入 / 云端嵌入两种模式下的字段可用性与状态说明。
        /// 两套地址密钥互斥：选了本机就不该再让用户去填远端地址，否则很容易
        /// "地址填了但没生效"或"以为在用本机、其实打到了云端"。
        /// </summary>
        private void ApplyEmbedMode()
        {
            if (_chkLocalEmbed == null || _chkOllama == null) return;
            bool local = _chkLocalEmbed.Checked;
            bool enabled = !_chkOllama.Checked;

            bool useRemote = enabled && !local;
            _embedBase.Enabled = useRemote;
            _embedKey.Enabled = useRemote;
            _fieldEmbedBase.Enabled = useRemote;
            _fieldEmbedKey.Enabled = useRemote;
            if (_localEmbedPreset != null) _localEmbedPreset.Enabled = enabled && local;
            _fieldEmbedBase.Invalidate();
            _fieldEmbedKey.Invalidate();

            AppSettings preview = new AppSettings { EmbeddingModel = _embed.Text.Trim(), UseLocalEmbedding = local };
            bool ready = LocalEmbeddingSetup.ModelDownloaded(preview);
            bool isQwen = LocalEmbeddingSetup.IsQwenSelected(preview);
            _lblLocalEmbedState.Text = local
                ? (ready
                    ? (isQwen ? "本机 Qwen3 模型已就绪" : "内置 BGE-Base-zh-v1.5 已就绪（无需下载）") + " · 笔记正文不出本机"
                    : (isQwen ? "Qwen3 高精度模型尚未下载，保存后首次索引时将自动引导下载（约 640 MB）"
                              : "BGE-Base-zh-v1.5 尚未就绪，首次索引时将自动准备"))
                : "会把笔记正文发送到你填写的嵌入服务做向量化";
            _lblLocalEmbedState.ForeColor = local && !ready ? Theme.Warn : Theme.Text3;
        }

        private void SetApiEnabled(bool en)
        {
            _base.Enabled = en;
            _key.Enabled = en;
            _chatModel.Enabled = en;
            _embed.Enabled = en;
            _embedBase.Enabled = en;
            _embedKey.Enabled = en;
            _embedDim.Enabled = en;
            _btnKey.Enabled = en;
            _btnTest.Enabled = en;
            _fieldBase.Enabled = en;
            _fieldKey.Enabled = en;
            _fieldEmbed.Enabled = en;
            _fieldEmbedBase.Enabled = en;
            _fieldEmbedKey.Enabled = en;
            _fieldEmbedDim.Enabled = en;
            _fieldBase.Invalidate();
            _fieldKey.Invalidate();
            _fieldEmbed.Invalidate();
            _fieldEmbedBase.Invalidate();
            _fieldEmbedKey.Invalidate();
            _fieldEmbedDim.Invalidate();
            UpdateKeyRequired();
        }

        // 访问密钥为空（且未启用 Ollama）时显示行内红色必填提示
        private void UpdateKeyRequired()
        {
            if (_errKey == null || _key == null || _chkOllama == null) return;
            bool need = !_chkOllama.Checked && string.IsNullOrEmpty(_key.Text.Trim());
            if (_errKey.Visible != need)
            {
                _errKey.Visible = need;
                LayoutForm();
            }
        }

        // #17 显示 / 隐藏密钥
        private void ToggleKeyVisibility()
        {
            _key.UseSystemPasswordChar = !_key.UseSystemPasswordChar;
            _btnKey.Text = _key.UseSystemPasswordChar ? "显示" : "隐藏";
        }

        // #18 测试连接
        private void OnTest()
        {
            string baseUrl = _base.Text.Trim();
            string key = _key.Text.Trim();
            string model = _chatModel.Text.Trim();
            _btnTest.Enabled = false;
            string old = _btnTest.Text;
            _btnTest.Text = "测试中…";

            Task.Run(delegate
            {
                TestResult tr;
                try { tr = Ctx.Client.TestConnection(baseUrl, key, model); }
                catch (Exception ex) { tr = new TestResult(); tr.Ok = false; tr.Message = ex.Message; }
                RunOnUi(delegate
                {
                    _btnTest.Text = old;
                    if (_chkOllama.Checked) SetApiEnabled(false); else _btnTest.Enabled = true;
                    Toast(tr.Message);
                });
            });
        }

        // #19 选择文件夹
        private void OnChoose()
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择 OneNote 笔记文件夹";
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    _dataDir.Text = dlg.SelectedPath;
                    if (!HasMd(dlg.SelectedPath)) Toast("该文件夹里没有找到笔记（.md）文件");
                    else Toast("已选择文件夹");
                }
            }
        }

        private static bool HasMd(string dir)
        {
            try
            {
                if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return false;
                string[] a = Directory.GetFiles(dir, "*.md", SearchOption.AllDirectories);
                if (a.Length > 0) return true;
                string[] b = Directory.GetFiles(dir, "*.markdown", SearchOption.AllDirectories);
                return b.Length > 0;
            }
            catch { return false; }
        }

        // #21 取消
        private void OnCancel()
        {
            ReloadFromStore();
            ApplyToForm();
            Toast("已放弃修改");
        }

        private void ReloadFromStore()
        {
            AppSettings fresh = Ctx.Store.Load();
            AppSettings s = Ctx.Settings;
            s.EngineBaseUrl = fresh.EngineBaseUrl;
            s.EngineExePath = fresh.EngineExePath;
            s.LlmApiBase = fresh.LlmApiBase;
            s.LlmApiKey = fresh.LlmApiKey;
            s.ChatModel = fresh.ChatModel;
            s.EmbeddingModel = fresh.EmbeddingModel;
            s.EmbeddingApiBase = fresh.EmbeddingApiBase;
            s.EmbeddingApiKey = fresh.EmbeddingApiKey;
            s.UseLocalEmbedding = fresh.UseLocalEmbedding;
            s.EmbeddingDimension = fresh.EmbeddingDimension;
            s.OneNoteDataDir = fresh.OneNoteDataDir;
            s.KnowledgeBaseName = fresh.KnowledgeBaseName;
            s.UseOllama = fresh.UseOllama;
            s.OllamaBaseUrl = fresh.OllamaBaseUrl;
            s.AdminUser = fresh.AdminUser;
            s.AdminPassword = fresh.AdminPassword;
            s.Normalize();
        }

        // #22 保存
        private void OnSave()
        {
            AppSettings s = Ctx.Settings;
            int newDim = ParseDimension(_embedDim.Text);
            string newEmbeddingBase = _embedBase.Text.Trim();
            // ★ 0.5.34：嵌入模式由复选框显式决定，不再从"地址是否为空"反推。
            // 旧推导在"用户清空地址想暂时留空"时会**静默切成用本机模型**，
            // 于是下一次索引把向量写进另一套向量空间，检索从此为空 —— 没有任何提示。
            bool newUseLocalEmbedding = _chkLocalEmbed.Checked;
            bool engineAffecting =
                s.EngineExePath != _enginePath.Text.Trim() ||
                s.ChatModel != _chatModel.Text.Trim() ||
                s.LlmApiKey != _key.Text.Trim() ||
                s.LlmApiBase != _base.Text.Trim() ||
                s.EmbeddingModel != _embed.Text.Trim() ||
                s.EmbeddingApiBase != newEmbeddingBase ||
                s.EmbeddingApiKey != _embedKey.Text.Trim() ||
                s.EmbeddingDimension != newDim ||
                s.UseLocalEmbedding != newUseLocalEmbedding ||
                s.UseOllama != _chkOllama.Checked;

            // 必填校验放在落盘之前：旧实现是先 Toast 再保存、再 Toast "已保存"，
            // 后一句把前一句的提醒顶掉了，用户只看到"设置已保存"，以为密钥已经填好。
            if (!_chkOllama.Checked && string.IsNullOrEmpty(_key.Text.Trim()))
            {
                Toast("请先填写访问密钥，再保存");
                _key.Focus();
                return;
            }

            s.LlmApiBase = _base.Text.Trim();
            s.LlmApiKey = _key.Text.Trim();
            s.ChatModel = _chatModel.Text.Trim();
            s.EmbeddingModel = _embed.Text.Trim();
            s.UseLocalEmbedding = newUseLocalEmbedding;
            s.EmbeddingApiBase = newEmbeddingBase;
            s.EmbeddingApiKey = _embedKey.Text.Trim();
            s.EmbeddingDimension = newDim;
            s.OneNoteDataDir = _dataDir.Text.Trim();
            s.KnowledgeBaseName = string.IsNullOrEmpty(_kbName.Text.Trim()) ? "NoteRAG-OneNote" : _kbName.Text.Trim();
            s.EngineExePath = _enginePath.Text.Trim();
            s.UseOllama = _chkOllama.Checked;
            s.OllamaBaseUrl = _ollama.Text.Trim();
            if (_chkAutoOpenOneNote != null) s.AutoOpenOneNote = _chkAutoOpenOneNote.Checked;
            if (_chkMdHotkeys != null) s.EnableMarkdownHotkeys = _chkMdHotkeys.Checked;
            if (_chkLiveMd != null) s.EnableLiveMarkdown = _chkLiveMd.Checked;
            s.Normalize();

            try
            {
                Ctx.Store.Save(s);
                Ctx.Sources = new SourceResolver(s.OneNoteDataDir);
                if (Ctx.Host != null) Ctx.Host.RefreshMarkdownHotkeys();
                ApplyEmbedMode();
                if (Ctx.Host != null && Ctx.Host.EngineUp && engineAffecting)
                    Toast("已保存，将在引擎下次启动时生效；检索配置有改动时请到「知识库」页重建索引");
                else
                    Toast("设置已保存");
            }
            catch (Exception ex)
            {
                Toast("保存失败：" + ex.Message);
            }
        }

        // 解析向量维度：非正整数一律回落到默认 1024（不做弹窗/校验动画，保持克制）。
        private static int ParseDimension(string text)
        {
            int d = 0;
            if (!string.IsNullOrEmpty(text) && int.TryParse(text.Trim(), out d) && d > 0)
                return d;
            return 1024;
        }
    }
}
