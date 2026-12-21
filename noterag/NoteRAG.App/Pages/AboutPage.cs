using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using NoteRAG.App.Ui;

namespace NoteRAG.App.Pages
{
    /// <summary>关于页：版本 / 能力说明 / 数据位置 / 两个按钮。</summary>
    public class AboutPage : PageBase
    {
        private Panel _content;
        private Label _path;
        private RoundedButton _btnOpenDir;
        private RoundedButton _btnRibbon;

        private Label _h3, _ver, _para, _list, _pathLabel;

        public AboutPage(AppContext ctx) : base(ctx)
        {
            BuildUi();
        }

        private void BuildUi()
        {
            _content = new Panel();
            _content.Dock = DockStyle.Fill;
            _content.BackColor = Theme.Surface;
            _content.AutoScroll = true;
            Controls.Add(_content);

            _h3 = new Label();
            _h3.Text = "NoteRAG";
            _h3.Font = Theme.FontBig;
            _h3.ForeColor = Theme.Text;
            _h3.AutoSize = true;
            _content.Controls.Add(_h3);

            _ver = new Label();
            // 不再把底层引擎名字摆在界面上（用户可见的地方一律只出现 NoteRAG）。
            // 开源组件的许可与版权声明按 MIT / Apache 等协议的要求，随包放在
            // {app}\docs\licenses\ 下 —— 那是合规必需、且属于"底层代码"范畴。
            _ver.Text = "版本 v" + Theme.AppVersion + " · " + Theme.EditionLabel;
            _ver.Font = Theme.FontSmall;
            _ver.ForeColor = Theme.Text3;
            _ver.AutoSize = true;
            _content.Controls.Add(_ver);

            _para = new Label();
            // 原文是"不用搬家、不用手动导出"（0.5.34 前）—— 与实现相反：
            // 应用读的是 graph\onenote_markdown 里的 Markdown 副本，"导出"这一步是"一键索引"里
            // 真实执行的一环。原话会让用户以为插件直接读活的 OneNote，出问题时自然找不到北。
            _para.Text = "把你在 OneNote 里多年积累的笔记，变成一个可以直接对话的私人知识库。笔记本身留在 OneNote 不动，NoteRAG 只维护一份本机可检索的副本。";
            _para.Font = Theme.FontSecondary;
            _para.ForeColor = Theme.Text2;
            _para.AutoSize = false;
            _content.Controls.Add(_para);

            _list = new Label();
            // 第三条原文是"不出网：读取、索引、检索全部在本机完成"（v0.5.10 改）。
            // "不出网"只在用本机 Ollama 时成立；一旦用云端模型，问答与向量化都要联网。
            // 这里把"哪里在本机"说准，并单独加一条把联网这件事讲明白 —— 用户有权知道文字出去了。
            _list.Text = "•  OneNote 原生 Markdown：输入 Markdown 按回车即转原生标题/列表/待办/引用/高亮代码框，支持 Ctrl+Shift+V/M/C 与 Alt+/ 快捷块\n" +
                         "•  实时同步与精准溯源：优先直读 OneNote 最新页面并按稳定 ID 精准跳回原文\n" +
                         "•  无缝侧边栏：启动自动贴合 OneNote 右侧，不遮挡笔记正文，随时可展开或自由拖拽\n" +
                         "•  内置离线向量模型：默认自带 BGE-Base-zh-v1.5 离线模型；使用云端对话模型时仅发送问题与相关片段";
            _list.Font = Theme.FontSecondary;
            _list.ForeColor = Theme.Text2;
            _list.AutoSize = false;
            _content.Controls.Add(_list);

            _pathLabel = new Label();
            _pathLabel.Text = "笔记副本目录：";
            _pathLabel.Font = Theme.FontSecondary;
            _pathLabel.ForeColor = Theme.Text2;
            _pathLabel.AutoSize = true;
            _content.Controls.Add(_pathLabel);

            _path = new Label();
            // 0.5.36：原来这里自己写了一份 "Consolas 9.5f"，和 Theme 里的等宽字体不是同一个值，
            // 界面就出现"同样是路径，大小不一样"。统一引用 Theme.FontCode。
            _path.Font = Theme.FontCode;
            _path.ForeColor = Theme.Primary;
            _path.AutoSize = false;
            _content.Controls.Add(_path);

            _btnOpenDir = new RoundedButton();
            _btnOpenDir.Primary = false;
            _btnOpenDir.Text = "打开数据目录";
            _btnOpenDir.Size = Theme.Sz(120, 36);
            _btnOpenDir.Click += OnOpenDir;
            _content.Controls.Add(_btnOpenDir);

            _btnRibbon = new RoundedButton();
            _btnRibbon.Primary = false;
            // 原文是「查看 OneNote 上的按钮」，点了只弹一句 Toast —— 一个看起来能跳转、
            // 实际上什么都不做的按钮，比没有按钮更糟。改成真的把 OneNote 叫到前台。
            _btnRibbon.Text = "打开 OneNote";
            _btnRibbon.Size = Theme.Sz(160, 36);
            _btnRibbon.Click += OnRibbon;
            _content.Controls.Add(_btnRibbon);

            _content.Resize += delegate { LayoutContent(); };
            LayoutContent();
        }

        private void LayoutContent()
        {
            if (_h3 == null) return;
            int w = _content.ClientSize.Width - Theme.S(44);
            if (w < Theme.S(300)) w = Theme.S(300);
            int x = Theme.S(24);
            int y = Theme.S(24);

            _h3.Location = new Point(x, y); y += Theme.S(36);
            _ver.Location = new Point(x, y); y += Theme.S(30);

            // 文案长度会随版本变化，高度必须实测而不是写死 —— 写死的话换行一多就被裁掉半行，
            // 而这页恰恰是"说明产品到底怎么工作"的地方，被裁掉就失去意义。
            _para.Width = w;
            _para.Height = MeasureText(_para.Text, _para.Font, w);
            _para.Location = new Point(x, y);
            y += _para.Height + Theme.S(10);

            _list.Width = w;
            _list.Height = MeasureText(_list.Text, _list.Font, w);
            _list.Location = new Point(x, y);
            y += _list.Height + Theme.S(12);

            // 标签和路径值放同一条基线：原来值比标签低 22px，看着像"路径掉到下一行"。
            _pathLabel.Location = new Point(x, y + Theme.S(2));
            _path.Location = new Point(x + _pathLabel.Width + Theme.S(4), y);
            _path.Width = Math.Max(Theme.S(120), w - _pathLabel.Width - Theme.S(4));
            _path.Height = Theme.S(28);
            y += Theme.S(44);

            _btnOpenDir.Location = new Point(x, y);
            _btnRibbon.Location = new Point(x + Theme.S(132), y);
            y += Theme.S(56);

            _content.AutoScrollMinSize = new Size(0, y);
        }

        public override void OnEnter()
        {
            RefreshPath();
        }

        private static int MeasureText(string text, Font font, int width)
        {
            if (width < Theme.S(60)) width = Theme.S(60);
            Size s = TextRenderer.MeasureText(text == null ? " " : text, font,
                new Size(width, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            return Math.Max(Theme.S(20), s.Height);
        }

        private void RefreshPath()
        {
            string dir = Ctx.Settings.OneNoteDataDir;
            _path.Text = string.IsNullOrEmpty(dir) ? "（未设置）" : dir;
            LayoutContent();
        }

        // #23 打开数据目录
        private void OnOpenDir(object sender, EventArgs e)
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
                Toast("已打开数据目录");
            }
            catch (Exception ex)
            {
                Toast("打开失败：" + ex.Message);
            }
        }

        // #24 打开 OneNote（"NoteRAG" 选项卡就在 OneNote 功能区上）
        private void OnRibbon(object sender, EventArgs e)
        {
            ShowRibbonView();
        }

        public void ShowRibbonView()
        {
            try
            {
                Process.Start("onenote.exe");
                Toast("已打开 OneNote，「NoteRAG」选项卡在功能区上");
            }
            catch (Exception ex)
            {
                Toast("没能打开 OneNote：" + ex.Message + "（请手动启动 OneNote 后查看功能区）");
            }
        }
    }
}
