using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NoteRAG.App;
using NoteRAG.App.Ui;

/// <summary>
/// 来源胶囊的视觉回归探针（0.5.36）。
///
/// 为什么需要它：胶囊是否被裁、会不会压住「查看原文」，在真实对话里要靠模型返回 8 个来源
/// 才能复现，既慢又不稳定。这里直接构造"最坏情况"——长标题、带 .md / .markdown 后缀、
/// 重复来源——把 ChatBubble 单独渲染成图片，一眼就能看出有没有被裁。
///
/// 只复用产品代码（Theme / ChatBubble / SourceResolver 的类型），不复制任何渲染逻辑，
/// 所以它反映的就是真实界面。
/// </summary>
internal static class ChipProbe
{
    [DllImport("user32.dll")] private static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
    [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();

    [STAThread]
    private static void Main(string[] args)
    {
        try { SetProcessDPIAware(); } catch { }
        Theme.Scale = 1.5f;                 // 与用户机器一致（150%）
        Application.EnableVisualStyles();

        string outPath = args.Length > 0 ? args[0] : "chip.png";

        ChatBubble b = new ChatBubble();
        b.IsUser = false;
        b.Markdown = true;
        b.SetThinking(false);

        // 最坏情况：一段带标题和列表的回答 + 9 个来源（含 1 个重复、2 个带后缀、几个长标题）
        string answer =
            "## 容器化与 Kubernetes 集群部署\n" +
            "你笔记里记录过的部署步骤可以归纳成三条：\n\n" +
            "1. 先用 **Docker** 把服务打成镜像，注意基础镜像的时区与字体；\n" +
            "2. 再用 `kubectl apply` 提交 Deployment 与 Service；\n" +
            "3. 最后用探针确认 Pod 真正就绪，而不是只看 `Running` 状态。\n\n" +
            "另外，笔记里提到过一次因为 `imagePullPolicy` 写成 Always 导致内网拉镜像超时的排查过程。";
        b.SetText(answer);

        string[] hints = new string[]
        {
            "其他（于 2026-9-2）",
            "Docker 入门.md",
            "Kubernetes 集群部署踩坑记录",
            "docker入门.markdown",
            "其他（于 2026-9-2）",          // 故意重复，验证去重
            "内网镜像仓库配置",
            "生产环境发布检查清单",
            "容器网络排查"
        };

        List<SourceInfo> sources = new List<SourceInfo>();
        for (int i = 0; i < hints.Length; i++)
        {
            SourceInfo si = new SourceInfo();
            si.PageHint = hints[i];
            si.RawTitle = hints[i];
            si.Section = "测试分区";
            si.Notebook = "快速笔记";
            sources.Add(si);
        }
        b.SetSources(sources);

        // ★ 关键：先把气泡挂到窗体上，再排版。
        // 真实界面里 RelayoutMessages 是挂载之后才跑的，这里必须复现同样的顺序。
        Form f = new Form();
        f.Text = "chip probe";
        f.FormBorderStyle = FormBorderStyle.None;
        f.BackColor = Theme.Surface;
        f.ClientSize = new Size(Theme.S(700), Theme.S(900));

        FlowLayoutPanel flow = new FlowLayoutPanel();
        flow.FlowDirection = FlowDirection.TopDown;
        flow.WrapContents = false;
        flow.AutoSize = true;
        flow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        flow.BackColor = Theme.Surface;
        flow.Location = new Point(Theme.S(16), Theme.S(16));
        flow.Margin = Padding.Empty;
        flow.Padding = Padding.Empty;
        f.Controls.Add(flow);

        // 用户气泡：纯文本（不过 markdown），多段落，验证自绘换行与高度
        ChatBubble u = new ChatBubble();
        u.IsUser = true;
        u.Markdown = false;
        u.SetText("帮我把 10 月 8 号那次会议里关于 Docker 部署的结论整理一下，\n顺便列一下当时定下来要谁去跟进。");
        flow.Controls.Add(u);

        // 报错气泡：红字纯文本
        ChatBubble e = new ChatBubble();
        e.IsUser = false;
        e.Markdown = false;
        e.SetTextError("这次没能拿到回答：模型服务返回 401（访问密钥无效）。到「设置」页更新密钥后重试。");
        flow.Controls.Add(e);

        flow.Controls.Add(b);

        f.Show();
        f.Activate();
        for (int i = 0; i < 8; i++) { Application.DoEvents(); System.Threading.Thread.Sleep(40); }

        u.LayoutBubble(u.PreferredWidth(Theme.S(560)));
        e.LayoutBubble(e.PreferredWidth(Theme.S(560)));
        b.LayoutBubble(b.PreferredWidth(Theme.S(560)));
        for (int i = 0; i < 8; i++) { Application.DoEvents(); System.Threading.Thread.Sleep(40); }

        int w = Math.Max(b.Width, Math.Max(u.Width, e.Width)) + Theme.S(32);
        int h = u.Height + e.Height + b.Height + Theme.S(16) * 2 + Theme.S(16);
        f.ClientSize = new Size(w, h);
        for (int i = 0; i < 12; i++) { Application.DoEvents(); System.Threading.Thread.Sleep(40); }

        using (Bitmap bmp = new Bitmap(f.Width, f.Height))
        {
            using (Graphics g = Graphics.FromImage(bmp))
            {
                IntPtr hdc = g.GetHdc();
                try { PrintWindow(f.Handle, hdc, 2); }
                finally { g.ReleaseHdc(hdc); }
            }
            bmp.Save(outPath, ImageFormat.Png);
        }
        Console.WriteLine("bubble=" + b.Width + "x" + b.Height + " saved=" + outPath);
        f.Close();
    }
}
