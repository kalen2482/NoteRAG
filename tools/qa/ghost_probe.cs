using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Reflection;
using System.Windows.Forms;
using NoteRAG.App;
using NoteRAG.App.Ui;

/// <summary>
/// 残影（ghost trail）屏幕抓取探针（0.5.39）。
///
/// PrintWindow 会让窗口"重画一遍"，天然看不到屏幕上残留的旧像素 —— 所以之前的
/// chip_probe / layout_probe 都拍不到残影。这里改用 Graphics.CopyFromScreen 直接抓屏幕，
/// 在流式回答进行中抓，并对比 ScrollPanel 的「开/关双缓冲」两种设置：
///   ghost_db_screen.png   —— 开双缓冲（当前产品行为）
///   ghost_nodb_screen.png —— 关双缓冲
/// 如果开双缓冲有残影、关双缓冲没有，就证明根因是「双缓冲 + AutoScroll 的 ScrollWindowEx」
/// 互相打架（ScrollWindowEx 滚动屏幕像素，而双缓冲的回缓冲仍是滚动前的内容，下一次局部重绘
/// 把旧内容又贴回旧位置 → 残影）。
/// </summary>
internal static class GhostProbe
{
    private const string Answer =
        "## 容器化与 Kubernetes 集群部署\n" +
        "你笔记里记录过的部署步骤可以归纳成三条：\n\n" +
        "1. 先用 **Docker** 把服务打成镜像，注意基础镜像的时区与字体；\n" +
        "2. 再用 `kubectl apply` 提交 Deployment 与 Service；\n" +
        "3. 最后用探针确认 Pod 真正就绪，而不是只看 `Running` 状态。\n\n" +
        "另外，笔记里提到过一次因为 `imagePullPolicy` 写成 Always 导致内网拉镜像超时的排查过程。\n\n" +
        "补充：发布前记得把探针的 initialDelaySeconds 调到 10 秒以上，否则滚动更新时会被误判为失败。\n\n" +
        "再补充一段够长的内容，确保正文高度明显超过视口、一定会触发自动滚动跟随。\n\n" +
        "关于滚动更新还有一个容易忽略的点：maxSurge 与 maxUnavailable 的组合决定了滚动期间\n" +
        "实际可用的副本数。默认值在某些集群上会让可用副本短暂降到零，业务侧表现为偶发 502。\n\n" +
        "网络这一层也要单独确认：Service 的 targetPort 与实际监听端口不一致时，Pod 状态是\n" +
        "Running、Endpoints 也有记录，但流量就是进不去，这类问题只看 Pod 状态永远查不出来。\n\n" +
        "最后是日志：容器日志默认写在节点磁盘上，没有配轮转的话，跑几个月就能把节点写满。\n" +
        "上线前把 logrotate 或 sidecar 方案确认一遍，比事后救火便宜得多。\n\n" +
        "再补一段：资源限制 requests/limits 不要照抄模板。requests 给太小会被调度到已经\n" +
        "吃满的节点上，limits 给太小则会在流量高峰被 OOMKill，而 OOMKill 在事件里只显示\n" +
        "成一次普通重启，很容易被当成偶发故障忽略掉。";

    [STAThread]
    private static void Main(string[] args)
    {
        try { SetProcessDPIAware(); } catch { }
        Theme.Scale = 1.5f;
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string outDir = args.Length > 0 ? args[0] : ".";
        string tag = args.Length > 1 ? args[1] : "db";
        bool doubleBuffer = !(args.Length > 2 && args[2] == "nodb");
        Run(outDir, tag, doubleBuffer);
        Console.WriteLine("done " + tag);
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool SetProcessDPIAware();

    private static List<SourceInfo> MakeSources()
    {
        string[] hints = new string[]
        {
            "特殊技巧（于 2026-9-2）", "RHCE（于 2026-9-2）", "内网镜像仓库配置",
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

    private static void ToggleDoubleBuffer(Control c, bool on)
    {
        MethodInfo mi = typeof(Control).GetMethod("SetStyle",
            BindingFlags.Instance | BindingFlags.NonPublic);
        if (mi == null) return;
        mi.Invoke(c, new object[] { ControlStyles.OptimizedDoubleBuffer, on });
        // DoubleBuffered = true 等价于 OptimizedDoubleBuffer | AllPaintingInWmPaint
        mi.Invoke(c, new object[] { ControlStyles.AllPaintingInWmPaint, on });
    }

    private static void Run(string outDir, string tag, bool doubleBuffer)
    {
        bool nested = tag.StartsWith("nested");

        Form f = new Form();
        f.StartPosition = FormStartPosition.Manual;
        f.Location = new Point(60, 60);
        f.ClientSize = new Size(Theme.S(880), Theme.S(300));   // ★ 压矮视口，强制内容溢出触发真实滚动
        f.FormBorderStyle = FormBorderStyle.None;
        f.TopMost = true;
        f.Text = "ghost " + tag;
        f.BackColor = Theme.Edge;
        f.Padding = new Padding(Theme.S(2));

        Control host;
        if (nested)
        {
            // 完整复刻 MainForm：Form(DoubleBuffered + 圆角 Region) → _body → _contentHost → page → ScrollPanel
            ToggleDoubleBuffer(f, true);
            using (System.Drawing.Drawing2D.GraphicsPath gp =
                Shape.Rounded(new Rectangle(0, 0, f.Width, f.Height), Theme.S(12)))
                f.Region = new Region(gp);

            Panel body = new Panel();
            body.Dock = DockStyle.Fill;
            body.BackColor = Theme.Bg;
            f.Controls.Add(body);

            Panel contentHost = new Panel();
            contentHost.Dock = DockStyle.Fill;
            contentHost.BackColor = Theme.Surface;
            body.Controls.Add(contentHost);

            Panel page = new Panel();
            page.Dock = DockStyle.Fill;
            page.BackColor = Theme.Surface;
            contentHost.Controls.Add(page);
            host = page;
        }
        else
        {
            host = f;
        }

        ScrollPanel sp = new ScrollPanel();
        sp.Dock = DockStyle.Fill;
        sp.BackColor = Theme.Surface;
        sp.AutoScroll = true;
        sp.SetDb(doubleBuffer);      // 用公开方法可靠开关（SetStyle 后 UpdateStyles）
        host.Controls.Add(sp);

        ChatBubble u = new ChatBubble();
        u.IsUser = true;
        u.Markdown = false;
        u.SetText("你能看到笔记中的具体内容吗？顺便把 Docker 部署的结论也整理一下。");
        sp.Controls.Add(u);

        ChatBubble a = new ChatBubble();
        a.IsUser = false;
        a.Markdown = true;
        a.SetThinking(true);
        sp.Controls.Add(a);

        int padT = Theme.S(22), padL = Theme.S(24), gap = Theme.S(14), padB = Theme.S(22);

        Action relayout = delegate
        {
            int avail = sp.ClientSize.Width - padL * 2;
            if (avail < Theme.S(200)) avail = Theme.S(200);
            int maxW = (int)(avail * 0.8);
            if (maxW < Theme.S(160)) maxW = Theme.S(160);

            ChatBubble[] bs = new ChatBubble[] { u, a };

            // ---- 第一趟：只量高宽（与生产代码 0.5.40 一致）----
            int[] ws = new int[bs.Length];
            int y = padT;
            for (int i = 0; i < bs.Length; i++)
            {
                ws[i] = bs[i].PreferredWidth(maxW);
                bs[i].LayoutBubble(ws[i]);
                y += bs[i].Height + gap;
            }
            int contentH = y + padB;

            int oldH = sp.AutoScrollMinSize.Height;
            int viewBottom = sp.ScrollY + sp.ClientSize.Height;
            bool wasAtBottom = (oldH - viewBottom) <= Theme.S(28);

            // ---- 第二趟：先定滚动，再按最终偏移摆位置 ----
            sp.BeginBulkPaint();
            try
            {
                sp.AutoScrollMinSize = new Size(0, contentH);
                if (wasAtBottom) sp.ScrollToBottom();

                Point off = sp.AutoScrollPosition;
                int yy = padT;
                for (int i = 0; i < bs.Length; i++)
                {
                    int x = bs[i].IsUser ? (padL + (avail - ws[i])) : padL;
                    bs[i].Location = new Point(x + off.X, yy + off.Y);
                    yy += bs[i].Height + gap;
                }
            }
            finally { sp.EndBulkPaint(); }
        };

        int step = 0;
        Timer t = new Timer();
        t.Interval = 20;
        t.Tick += delegate
        {
            step++;
            if (step <= 40)
            {
                a.SetThinking(false);
                int take = Math.Min(Answer.Length, Answer.Length * step / 40);
                a.SetText(Answer.Substring(0, take));
                if (step >= 12) a.SetSources(MakeSources());   // 来源胶囊提前出现，参与位移
                // ★ 模拟真实流式：一帧里连续重排多次（每次都会触发 ScrollWindowEx blit），
                //   但**不**强制重绘 —— 让消息循环按自己的节奏插 WM_PAINT，
                //   这正是真实链路里"blit 累积 + 局部重绘"的形态。
                for (int k = 0; k < 5; k++) relayout();

                // ★ 确定性断言：不靠肉眼，直接看气泡在视口里的坐标是否自洽。
                //   Location 是视口坐标（AutoScroll 会让子控件随滚动平移），所以：
                //     · 相邻气泡之间不能重叠（前一个底 + 间距 <= 后一个顶）
                //     · 滚到底时最后一条的底边不能超出视口
                int gapV = Theme.S(14);
                if (u.Bottom + gapV > a.Top + 1)
                    Console.WriteLine("!! OVERLAP step=" + step + " uBottom=" + u.Bottom + " aTop=" + a.Top);
                if (a.Bottom > sp.ClientSize.Height + 1)
                    Console.WriteLine("!! CLIPPED step=" + step + " aBottom=" + a.Bottom + " view=" + sp.ClientSize.Height);
                if ((step % 4) == 0)
                    Console.WriteLine("   step=" + step + " u.Top=" + u.Top + " a.Top=" + a.Top
                        + " a.H=" + a.Height + " aBottom=" + a.Bottom + " scrollY=" + sp.ScrollY + "/" + sp.MaxScroll);
                if (step == 18 || step == 22 || step == 26 || step == 30)
                {
                    // ★ 先抓"重排后、绘制前"的屏幕：这时 ScrollWindowEx 已经 blit 过，
                    //   如果残影来自滚动 blit 与子控件 SetWindowPos 打架，这一张就会露出来。
                    Capture(f, outDir, tag + "_mid" + step + "_pre");
                    Console.WriteLine("step " + step + " scrollY=" + sp.ScrollY + " max=" + sp.MaxScroll
                        + " content=" + sp.AutoScrollMinSize.Height + " view=" + sp.ClientSize.Height);
                    // ★ Update() 同步把挂起的 WM_PAINT 全部画完（而不是 DoEvents —— 那会让
                    //   定时器重入、step 直接跳到底）。画完再抓，才是用户真正看到的画面。
                    f.Update();
                    Capture(f, outDir, tag + "_mid" + step + "_post");
                }
            }
            else
            {
                t.Stop();
                f.Update();
                Capture(f, outDir, tag + "_end");
                f.Close();
            }
        };
        f.Shown += delegate { t.Start(); };
        Application.Run(f);
    }

    private static void Capture(Form f, string outDir, string tag)
    {
        // 屏幕抓取：拿到"屏幕上真实残留的像素"
        try
        {
            Rectangle b = f.Bounds;
            using (Bitmap bmp = new Bitmap(b.Width, b.Height))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                    g.CopyFromScreen(b.Location, Point.Empty, b.Size);
                bmp.Save(System.IO.Path.Combine(outDir, "ghost_" + tag + "_screen.png"), ImageFormat.Png);
            }
            Console.WriteLine("screen captured " + tag);
        }
        catch (Exception ex) { Console.WriteLine("screen capture failed " + tag + ": " + ex.Message); }
    }
}
