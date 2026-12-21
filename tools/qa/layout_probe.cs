using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using NoteRAG.App;
using NoteRAG.App.Ui;

/// <summary>
/// 对话气泡堆叠回归探针（0.5.39）。
///
/// 复现"回复过程中气泡叠在一起"的现场：真实 ScrollPanel(AutoScroll) + 真实 ChatBubble，
/// 把一条 AI 回答按流式分 20 步逐步变长，每步重排并滚到底。
/// 分别用两套摆放逻辑各渲染一张图：
///   layout_old.png —— 旧逻辑：把 AutoScrollPosition（滚动偏移）减进每个气泡 Location；
///   layout_new.png —— 新逻辑：气泡一律按内容坐标摆放，滚动交给 AutoScroll 容器。
/// 旧逻辑在滚动偏移变化时会漂移/重叠，新逻辑保持稳定。
/// </summary>
internal static class LayoutProbe
{
    [DllImport("user32.dll")] private static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
    [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();

    private const string Answer =
        "## 容器化与 Kubernetes 集群部署\n" +
        "你笔记里记录过的部署步骤可以归纳成三条：\n\n" +
        "1. 先用 **Docker** 把服务打成镜像，注意基础镜像的时区与字体；\n" +
        "2. 再用 `kubectl apply` 提交 Deployment 与 Service；\n" +
        "3. 最后用探针确认 Pod 真正就绪，而不是只看 `Running` 状态。\n\n" +
        "另外，笔记里提到过一次因为 `imagePullPolicy` 写成 Always 导致内网拉镜像超时的排查过程。\n\n" +
        "补充：发布前记得把探针的 initialDelaySeconds 调到 10 秒以上，否则滚动更新时会被误判为失败。";

    [STAThread]
    private static void Main(string[] args)
    {
        try { SetProcessDPIAware(); } catch { }
        Theme.Scale = 1.5f;
        Application.EnableVisualStyles();
        string outDir = args.Length > 0 ? args[0] : ".";
        Render(outDir, "old", true);
        Render(outDir, "new", false);
        Console.WriteLine("layout probes written to " + outDir);
    }

    private static List<SourceInfo> MakeSources()
    {
        string[] hints = new string[]
        {
            "Docker 入门", "Kubernetes 集群部署踩坑记录", "内网镜像仓库配置",
            "生产环境发布检查清单", "容器网络排查"
        };
        List<SourceInfo> list = new List<SourceInfo>();
        for (int i = 0; i < hints.Length; i++)
        {
            SourceInfo si = new SourceInfo();
            si.PageHint = hints[i];
            si.RawTitle = hints[i];
            si.Section = "测试分区";
            si.Notebook = "快速笔记";
            list.Add(si);
        }
        return list;
    }

    private static void Render(string outDir, string tag, bool oldBuggy)
    {
        Form f = new Form();
        f.Text = "layout probe " + tag;
        f.FormBorderStyle = FormBorderStyle.None;
        f.BackColor = Theme.Surface;
        f.ClientSize = new Size(Theme.S(660), Theme.S(380));

        ScrollPanel sp = new ScrollPanel();
        sp.Dock = DockStyle.Fill;
        sp.BackColor = Theme.Surface;
        sp.AutoScroll = true;
        f.Controls.Add(sp);

        ChatBubble u = new ChatBubble();
        u.IsUser = true;
        u.Markdown = false;
        u.SetText("帮我把 10 月 8 号那次会议里关于 Docker 部署的结论整理一下，顺便列一下当时定下来要谁去跟进。");
        sp.Controls.Add(u);

        ChatBubble a = new ChatBubble();
        a.IsUser = false;
        a.Markdown = true;
        a.SetThinking(true);
        sp.Controls.Add(a);

        f.Show();
        f.Activate();
        Application.DoEvents();

        int padT = Theme.S(22), padL = Theme.S(24), gap = Theme.S(14), padB = Theme.S(22);
        int avail = sp.ClientSize.Width - padL * 2;
        if (avail < Theme.S(200)) avail = Theme.S(200);
        int maxW = (int)(avail * 0.8);
        if (maxW < Theme.S(160)) maxW = Theme.S(160);

        ChatBubble[] bubbles = new ChatBubble[] { u, a };

        // 流式：20 步逐步变长，每步重排 + 滚到底（与真实 Send 的跟随逻辑一致）
        for (int step = 0; step < 20; step++)
        {
            int take = (step + 1) * Answer.Length / 20;
            a.SetThinking(false);
            a.SetText(Answer.Substring(0, take));
            Relayout(sp, bubbles, oldBuggy, padT, padL, gap, padB, avail, maxW);
            sp.ScrollToBottom();
            Application.DoEvents();
        }
        // 收尾：完整正文 + 来源
        a.SetText(Answer);
        a.SetSources(MakeSources());
        Relayout(sp, bubbles, oldBuggy, padT, padL, gap, padB, avail, maxW);
        sp.ScrollToBottom();

        for (int i = 0; i < 12; i++) { Application.DoEvents(); System.Threading.Thread.Sleep(30); }

        // 记录新逻辑下两个气泡的最终内容坐标，便于在控制台核对是否重叠
        Console.WriteLine(tag + ": user.Y=" + u.Top + " user.H=" + u.Height +
                          " ai.Y=" + a.Top + " ai.H=" + a.Height +
                          " minH=" + sp.AutoScrollMinSize.Height + " scrollY=" + sp.ScrollY);

        string path = System.IO.Path.Combine(outDir, "layout_" + tag + ".png");
        using (Bitmap bmp = new Bitmap(f.Width, f.Height))
        {
            using (Graphics g = Graphics.FromImage(bmp))
            {
                IntPtr hdc = g.GetHdc();
                try { PrintWindow(f.Handle, hdc, 2); }
                finally { g.ReleaseHdc(hdc); }
            }
            bmp.Save(path, ImageFormat.Png);
        }
        Console.WriteLine("saved " + path);
        f.Close();
    }

    private static void Relayout(ScrollPanel sp, ChatBubble[] bubbles, bool oldBuggy,
        int padT, int padL, int gap, int padB, int avail, int maxW)
    {
        // 旧逻辑：先取一次滚动偏移，随后逐个减进 Location（有状态、可漂移）
        Point off = sp.AutoScrollPosition;

        int y = padT;
        for (int i = 0; i < bubbles.Length; i++)
        {
            ChatBubble b = bubbles[i];
            int w = b.PreferredWidth(maxW);
            b.LayoutBubble(w);
            int x = b.IsUser ? (padL + (avail - w)) : padL;
            if (oldBuggy) b.Location = new Point(x + off.X, y + off.Y);
            else b.Location = new Point(x, y);
            y += b.Height + gap;
        }
        sp.AutoScrollMinSize = new Size(0, y + padB);
    }
}
