using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Net;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    internal enum SetupGuideChoice { SetupAndIndex, Settings, Later }

    internal static class SetupGuideDialog
    {
        private const int W = 540;
        private const int H = 510;

        public static SetupGuideChoice Show(IWin32Window owner)
        {
            return Show(owner, null, null);
        }

        public static SetupGuideChoice Show(IWin32Window owner, AppSettings settings, SettingsStore store)
        {
            int w = Theme.S(W), h = Theme.S(H);
            Form dlg = new Form
            {
                Text = "NoteRAG 首次配置向导",
                FormBorderStyle = FormBorderStyle.None,
                StartPosition = FormStartPosition.CenterParent,
                ClientSize = new Size(w, h),
                Padding = new Padding(Theme.S(2)),
                BackColor = Theme.Edge,
                ShowInTaskbar = false,
                MaximizeBox = false,
                MinimizeBox = false,
                KeyPreview = true
            };
            using (GraphicsPath p = Shape.Rounded(new Rectangle(0, 0, w, h), Theme.CardRadiusPx))
                dlg.Region = new Region(p);

            Panel root = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Surface };
            dlg.Controls.Add(root);

            int x = Theme.S(26), cw = w - Theme.S(56);

            // 顶部步骤指示与标题
            Label stepBadge = new Label
            {
                Left = x, Top = Theme.S(18), Width = cw, Height = Theme.S(20),
                Font = Theme.FontSmallBold, ForeColor = Theme.Primary,
                Text = "第 1 步 / 共 2 步 · 配置 AI 对话模型（可跳过）"
            };
            Label titleLbl = new Label
            {
                Left = x, Top = Theme.S(40), Width = cw, Height = Theme.S(34),
                Font = Theme.FontBig, ForeColor = Theme.Text,
                Text = "欢迎使用 NoteRAG"
            };
            root.Controls.Add(stepBadge);
            root.Controls.Add(titleLbl);

            // ========== 第 1 步面板：对话模型 API / Ollama 配置（支持跳过） ==========
            Panel p1 = new Panel
            {
                Bounds = new Rectangle(x, Theme.S(80), cw, Theme.S(358)),
                BackColor = Theme.Surface
            };
            root.Controls.Add(p1);

            Label p1Desc = new Label
            {
                Bounds = new Rectangle(0, 0, cw, Theme.S(38)),
                Font = Theme.FontSmall, ForeColor = Theme.Text2,
                Text = "NoteRAG 不绑定任何模型或收费接口：支持任意 OpenAI 兼容 API（仅以 DPAPI 加密存本机），也可勾选改用本机 Ollama。"
            };
            p1.Controls.Add(p1Desc);

            bool initOllama = settings != null && settings.UseOllama;
            CheckBox chkOllama = new CheckBox
            {
                Text = "改用本机 Ollama（完全离线运行，无需 API Key）",
                Checked = initOllama,
                Font = Theme.FontBodyBold,
                ForeColor = Theme.Text,
                AutoSize = false,
                Bounds = new Rectangle(0, Theme.S(46), cw, Theme.S(26))
            };
            p1.Controls.Add(chkOllama);

            // 云端 API 区块
            Panel cloudBox = new Panel { Bounds = new Rectangle(0, Theme.S(78), cw, Theme.S(212)), BackColor = Theme.Surface };
            p1.Controls.Add(cloudBox);

            AddLabel(cloudBox, "服务地址（OpenAI 兼容 Base URL）", Theme.FontSmallBold, Theme.Text2, new Rectangle(0, 0, cw, Theme.S(18)));
            TextBox txtBaseUrl = new TextBox
            {
                Font = Theme.FontInput,
                Bounds = new Rectangle(0, Theme.S(22), cw, Theme.S(26)),
                Text = (settings != null && !string.IsNullOrEmpty(settings.LlmApiBase)) ? settings.LlmApiBase : "https://api.deepseek.com/v1"
            };
            cloudBox.Controls.Add(txtBaseUrl);

            AddLabel(cloudBox, "访问密钥（API Key · 仅加密保存在本机）", Theme.FontSmallBold, Theme.Text2, new Rectangle(0, Theme.S(58), cw, Theme.S(18)));
            TextBox txtApiKey = new TextBox
            {
                Font = Theme.FontInput,
                UseSystemPasswordChar = true,
                Bounds = new Rectangle(0, Theme.S(80), cw - Theme.S(76), Theme.S(26)),
                Text = settings != null ? (settings.LlmApiKey ?? "") : ""
            };
            RoundedButton btnEye = new RoundedButton
            {
                Primary = false, Text = "显示",
                Bounds = new Rectangle(cw - Theme.S(68), Theme.S(78), Theme.S(68), Theme.S(28))
            };
            btnEye.Click += delegate
            {
                txtApiKey.UseSystemPasswordChar = !txtApiKey.UseSystemPasswordChar;
                btnEye.Text = txtApiKey.UseSystemPasswordChar ? "显示" : "隐藏";
            };
            cloudBox.Controls.Add(txtApiKey);
            cloudBox.Controls.Add(btnEye);

            AddLabel(cloudBox, "对话模型 ID（请按你的 API 服务商填写，如 deepseek-chat / gpt-4o-mini）", Theme.FontSmallBold, Theme.Text2, new Rectangle(0, Theme.S(116), cw, Theme.S(18)));
            TextBox txtModel = new TextBox
            {
                Font = Theme.FontInput,
                Bounds = new Rectangle(0, Theme.S(138), cw, Theme.S(26)),
                Text = (settings != null && !string.IsNullOrEmpty(settings.ChatModel)) ? settings.ChatModel : ""
            };
            cloudBox.Controls.Add(txtModel);

            // Ollama 区块
            Panel ollamaBox = new Panel { Bounds = new Rectangle(0, Theme.S(78), cw, Theme.S(212)), BackColor = Theme.Surface, Visible = false };
            p1.Controls.Add(ollamaBox);

            AddLabel(ollamaBox, "本机 Ollama 服务地址", Theme.FontSmallBold, Theme.Text2, new Rectangle(0, 0, cw, Theme.S(18)));
            TextBox txtOllamaUrl = new TextBox
            {
                Font = Theme.FontInput,
                Bounds = new Rectangle(0, Theme.S(22), cw, Theme.S(26)),
                Text = (settings != null && !string.IsNullOrEmpty(settings.OllamaBaseUrl)) ? settings.OllamaBaseUrl : "http://127.0.0.1:11434"
            };
            ollamaBox.Controls.Add(txtOllamaUrl);

            AddLabel(ollamaBox, "本地模型名称（如 qwen2.5:7b / deepseek-r1:8b）", Theme.FontSmallBold, Theme.Text2, new Rectangle(0, Theme.S(60), cw, Theme.S(18)));
            TextBox txtOllamaModel = new TextBox
            {
                Font = Theme.FontInput,
                Bounds = new Rectangle(0, Theme.S(82), cw, Theme.S(26)),
                Text = (settings != null && !string.IsNullOrEmpty(settings.ChatModel)) ? settings.ChatModel : "qwen2.5:7b"
            };
            ollamaBox.Controls.Add(txtOllamaModel);
            AddLabel(ollamaBox, "使用前请确保本机 Ollama 服务已启动，并已拉取对应对话模型。", Theme.FontSmall, Theme.Text3, new Rectangle(0, Theme.S(120), cw, Theme.S(36)));

            Action syncMode = delegate
            {
                bool useOll = chkOllama.Checked;
                cloudBox.Visible = !useOll;
                ollamaBox.Visible = useOll;
            };
            chkOllama.CheckedChanged += delegate { syncMode(); };
            syncMode();

            // 测试连接行
            RoundedButton btnTest = new RoundedButton
            {
                Primary = false, Text = "测试连接",
                Bounds = new Rectangle(0, Theme.S(300), Theme.S(92), Theme.S(30))
            };
            Label lblTestStatus = new Label
            {
                Bounds = new Rectangle(Theme.S(102), Theme.S(298), cw - Theme.S(102), Theme.S(38)),
                Font = Theme.FontSmall, ForeColor = Theme.Text3,
                Text = "填写好 API Key 或启用本机 Ollama 后可测试连通性；也可直接点右下角「跳过此步」。"
            };
            p1.Controls.Add(btnTest);
            p1.Controls.Add(lblTestStatus);

            btnTest.Click += delegate
            {
                btnTest.Enabled = false;
                lblTestStatus.ForeColor = Theme.Text2;
                lblTestStatus.Text = "正在测试模型服务连通性…";
                bool useOll = chkOllama.Checked;
                string bUrl = useOll ? txtOllamaUrl.Text.Trim() : txtBaseUrl.Text.Trim();
                string key = txtApiKey.Text.Trim();
                string mdl = useOll ? txtOllamaModel.Text.Trim() : txtModel.Text.Trim();

                Task.Run(delegate
                {
                    bool ok = false;
                    string msg;
                    try
                    {
                        if (useOll)
                        {
                            string u = (string.IsNullOrEmpty(bUrl) ? "http://127.0.0.1:11434" : bUrl).TrimEnd('/') + "/api/tags";
                            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(u);
                            AppSettings.ApplyLoopbackNoProxy(req);
                            req.Method = "GET";
                            req.Timeout = 5000;
                            using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                            {
                                ok = resp.StatusCode == HttpStatusCode.OK;
                                msg = ok ? "✓ 本机 Ollama 服务已连通" : ("响应码 " + (int)resp.StatusCode);
                            }
                        }
                        else
                        {
                            AppSettings tmp = new AppSettings();
                            WeknoraClient cli = new WeknoraClient(tmp);
                            TestResult tr = cli.TestConnection(bUrl, key, mdl);
                            ok = tr.Ok;
                            msg = tr.Message;
                        }
                    }
                    catch (Exception ex)
                    {
                        msg = ex.Message;
                    }
                    if (!dlg.IsDisposed && dlg.IsHandleCreated)
                    {
                        try
                        {
                            dlg.BeginInvoke((Action)delegate
                            {
                                btnTest.Enabled = true;
                                lblTestStatus.ForeColor = ok ? Theme.Ok : Theme.Warn;
                                lblTestStatus.Text = msg ?? (ok ? "连接成功" : "连接失败");
                            });
                        }
                        catch { }
                    }
                });
            };

            // ========== 第 2 步面板：本地离线索引 + OneNote 手动加载项提醒 ==========
            Panel p2 = new Panel
            {
                Bounds = new Rectangle(x, Theme.S(80), cw, Theme.S(358)),
                BackColor = Theme.Surface,
                Visible = false
            };
            root.Controls.Add(p2);

            AddLabel(p2, "NoteRAG 已内置离线中文向量模型（BGE-Base-zh-v1.5），无需下载即可建立本地 RAG 索引：",
                Theme.FontSmall, Theme.Text2, new Rectangle(0, 0, cw, Theme.S(36)));
            AddLabel(p2, "1. 启动本地向量组件并从桌面版 OneNote 同步笔记（不上传第三方云端）；\n2. 索引过程默认 5 秒后自动缩小到后台运行，不阻塞 OneNote，完成后会弹系统气泡通知。",
                Theme.FontBody, Theme.Text, new Rectangle(0, Theme.S(40), cw, Theme.S(64)));

            Panel addinWarn = new Panel
            {
                Bounds = new Rectangle(0, Theme.S(114), cw, Theme.S(170)),
                BackColor = Theme.WarnSoft
            };
            addinWarn.Paint += delegate(object s, PaintEventArgs e)
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (GraphicsPath rp = Shape.Rounded(new Rectangle(0, 0, addinWarn.Width - 1, addinWarn.Height - 1), Theme.RadiusPx))
                using (Pen pen = new Pen(Color.FromArgb(245, 208, 148), Theme.LineW))
                    e.Graphics.DrawPath(pen, rp);
            };
            p2.Controls.Add(addinWarn);
            AddLabel(addinWarn, "⚠️ OneNote 加载项启用提醒（重要）",
                Theme.FontBodyBold, Theme.Warn, new Rectangle(Theme.S(14), Theme.S(12), cw - Theme.S(28), Theme.S(22)));
            AddLabel(addinWarn,
                "• 仅支持 Office 桌面版 OneNote（2016/2019/2021/2024/365），不支持 Windows 商店版 UWP。\n" +
                "• 部分版本（如 OneNote 2016 / 32 位 Office / 受限环境）如安装后顶部未显示「NoteRAG」选项卡：\n" +
                "  请在 OneNote 点「文件 → 选项 → 加载项 → 管理：COM 加载项 → 转到」手动勾选 NoteRAG；\n" +
                "  或打开侧边栏「设置」点「🔧 一键修复加载项」后重启 OneNote。",
                Theme.FontSmall, Theme.Text, new Rectangle(Theme.S(14), Theme.S(38), cw - Theme.S(28), Theme.S(122)));

            AddLabel(p2, "提示：随时可在右侧栏「设置 → 🩺 一键诊断」复制脱敏环境报告反馈给开发者。",
                Theme.FontSmall, Theme.Text3, new Rectangle(0, Theme.S(296), cw, Theme.S(36)));

            // ========== 底部导航按钮 ==========
            int btnY = Theme.S(454);
            int btnW = Theme.S(112);
            int btnH = Theme.S(34);

            // Step 1 buttons
            RoundedButton btnSkip = new RoundedButton
            {
                Primary = false, Text = "跳过此步",
                Bounds = new Rectangle(w - x - btnW * 2 - Theme.S(10), btnY, btnW, btnH)
            };
            RoundedButton btnSaveNext = new RoundedButton
            {
                Primary = true, Text = "保存并下一步",
                Bounds = new Rectangle(w - x - btnW, btnY, btnW, btnH)
            };

            // Step 2 buttons
            RoundedButton btnPrev = new RoundedButton
            {
                Primary = false, Text = "上一步",
                Bounds = new Rectangle(x, btnY, Theme.S(94), btnH),
                Visible = false
            };
            RoundedButton btnLater = new RoundedButton
            {
                Primary = false, Text = "稍后再说",
                Bounds = new Rectangle(w - x - btnW * 2 - Theme.S(10), btnY, btnW, btnH),
                Visible = false
            };
            RoundedButton btnStartIndex = new RoundedButton
            {
                Primary = true, Text = "立即后台索引",
                Bounds = new Rectangle(w - x - btnW, btnY, btnW, btnH),
                Visible = false
            };

            root.Controls.Add(btnSkip);
            root.Controls.Add(btnSaveNext);
            root.Controls.Add(btnPrev);
            root.Controls.Add(btnLater);
            root.Controls.Add(btnStartIndex);

            Action<int> goToStep = delegate(int step)
            {
                bool s1 = step == 1;
                p1.Visible = s1;
                p2.Visible = !s1;
                btnSkip.Visible = s1;
                btnSaveNext.Visible = s1;
                btnPrev.Visible = !s1;
                btnLater.Visible = !s1;
                btnStartIndex.Visible = !s1;
                stepBadge.Text = s1
                    ? "第 1 步 / 共 2 步 · 配置 AI 对话模型（可跳过）"
                    : "第 2 步 / 共 2 步 · 本地离线索引与 OneNote 加载项提醒";
                titleLbl.Text = s1 ? "配置 AI 对话模型" : "准备本地知识库索引";
            };

            btnSkip.Click += delegate { goToStep(2); };
            btnSaveNext.Click += delegate
            {
                if (settings != null)
                {
                    settings.UseOllama = chkOllama.Checked;
                    if (chkOllama.Checked)
                    {
                        settings.OllamaBaseUrl = string.IsNullOrWhiteSpace(txtOllamaUrl.Text) ? "http://127.0.0.1:11434" : txtOllamaUrl.Text.Trim();
                        if (!string.IsNullOrWhiteSpace(txtOllamaModel.Text))
                            settings.ChatModel = txtOllamaModel.Text.Trim();
                    }
                    else
                    {
                        if (!string.IsNullOrWhiteSpace(txtBaseUrl.Text))
                            settings.LlmApiBase = txtBaseUrl.Text.Trim();
                        settings.LlmApiKey = txtApiKey.Text.Trim();
                        if (!string.IsNullOrWhiteSpace(txtModel.Text))
                            settings.ChatModel = txtModel.Text.Trim();
                    }
                    if (store != null)
                    {
                        try { store.Save(settings); } catch { }
                    }
                }
                goToStep(2);
            };
            btnPrev.Click += delegate { goToStep(1); };
            btnLater.Click += delegate { dlg.Tag = SetupGuideChoice.Later; dlg.Close(); };
            btnStartIndex.Click += delegate { dlg.Tag = SetupGuideChoice.SetupAndIndex; dlg.Close(); };

            dlg.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape) { dlg.Tag = SetupGuideChoice.Later; dlg.Close(); }
            };

            goToStep(1);
            dlg.ShowDialog(owner);
            SetupGuideChoice result = dlg.Tag is SetupGuideChoice ? (SetupGuideChoice)dlg.Tag : SetupGuideChoice.Later;
            dlg.Dispose();
            return result;
        }

        private static void AddLabel(Control parent, string text, Font font, Color color, Rectangle bounds)
        {
            Label label = new Label { Text = text, Font = font, ForeColor = color, AutoSize = false, Bounds = bounds };
            parent.Controls.Add(label);
        }
    }
}
