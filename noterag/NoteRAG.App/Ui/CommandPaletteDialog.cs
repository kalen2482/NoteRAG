using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    internal sealed class CommandPaletteDialog : Form
    {
        private readonly MainForm _host;
        private readonly TextBox _query;
        private readonly ListBox _results;
        private readonly List<CommandItem> _all;
        private List<CommandItem> _shown;

        private sealed class CommandItem
        {
            public string Name;
            public string Hint;
            public Action Run;
            public override string ToString() { return Name + "    ·    " + Hint; }
        }

        public static void Show(MainForm host)
        {
            using (CommandPaletteDialog dlg = new CommandPaletteDialog(host)) dlg.ShowDialog(host);
        }

        private CommandPaletteDialog(MainForm host)
        {
            _host = host;
            Text = "NoteRAG 命令面板";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            MaximizeBox = false;
            ClientSize = new Size(Theme.S(570), Theme.S(390));
            BackColor = Theme.Surface;
            Font = Theme.FontBody;

            _all = new List<CommandItem>
            {
                Item("打开对话", "向笔记提问", delegate { _host.NavTo("chat"); }),
                Item("打开 OneNote 并贴边", "唤起桌面版 OneNote 并左右无缝对齐", delegate { _host.OpenOneNoteAndDock(); }),
                Item("粘贴 Markdown 到 OneNote", "Ctrl+Shift+V 原生排版与代码高亮", delegate
                {
                    string clip = "";
                    try { if (Clipboard.ContainsText()) clip = Clipboard.GetText(); } catch { }
                    System.Threading.Tasks.Task.Run(delegate
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.PasteMarkdownAtCursor(clip);
                        try { _host.BeginInvoke((Action)delegate { _host.ShowToast(res.Message); }); } catch { }
                    });
                }),
                Item("转换 OneNote 选区为 Markdown 排版", "Ctrl+Shift+M 原地渲染选中文本", delegate
                {
                    System.Threading.Tasks.Task.Run(delegate
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.ConvertSelectionOrPage();
                        try { _host.BeginInvoke((Action)delegate { _host.ShowToast(res.Message); }); } catch { }
                    });
                }),
                Item("复制当前 OneNote 页为 Markdown", "Ctrl+Shift+C 反向导出", delegate
                {
                    MarkdownActionResult res = LiveMarkdownEngine.CopyCurrentPageAsMarkdown();
                    _host.ShowToast(res.Message);
                }),
                Item("插入 Notion 风格块菜单", "Alt+/ 提示框、代码框与表格", delegate
                {
                    SlashBlockPopup.ShowNearCursor(delegate(string m) { try { _host.BeginInvoke((Action)delegate { _host.ShowToast(m); }); } catch { } });
                }),
                Item("分析当前 OneNote 页面", "自动读取正在查看的 OneNote 页面并生成摘要", delegate { _host.AnalyzeCurrentOneNotePage(); }),
                Item("打开知识库", "查看索引和笔记库状态", delegate { _host.NavTo("kb"); }),
                Item("重新索引笔记", "从 OneNote 实时同步并更新索引", delegate { _host.StartIndex(); }),
                Item("打开设置", "模型、向量、Markdown 快捷键与笔记目录", delegate { _host.NavTo("settings"); }),
                Item("打开关于", "版本和数据位置", delegate { _host.NavTo("about"); })
            };
            Label title = new Label { Text = "命令面板", Font = Theme.FontBig, AutoSize = true, ForeColor = Theme.Text, Location = new Point(Theme.S(18), Theme.S(16)) };
            Controls.Add(title);
            _query = new TextBox { Font = Theme.NativePt(13, FontStyle.Regular), Location = new Point(Theme.S(18), Theme.S(54)), Size = new Size(Theme.S(534), Theme.S(34)) };
            _query.TextChanged += delegate { Filter(); };
            _query.KeyDown += OnQueryKeyDown;
            Controls.Add(_query);
            // ListBox 是原生控件：用像素字号，否则列表项比上面输入框的字小一圈。
            _results = new ListBox { Font = Theme.NativePt(10.5, FontStyle.Regular), IntegralHeight = false, Location = new Point(Theme.S(18), Theme.S(98)), Size = new Size(Theme.S(534), Theme.S(248)), BorderStyle = BorderStyle.FixedSingle };
            _results.DoubleClick += delegate { RunSelected(); };
            _results.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { RunSelected(); e.SuppressKeyPress = true; }
                else if (e.KeyCode == Keys.Escape) { Close(); e.SuppressKeyPress = true; }
            };
            Controls.Add(_results);
            Label foot = new Label { Text = "输入关键词筛选 · ↑↓ 选择 · Enter 执行 · Esc 关闭 · Ctrl+Shift+P 打开", Font = Theme.FontSmall, ForeColor = Theme.Text3, AutoSize = true, Location = new Point(Theme.S(18), Theme.S(358)) };
            Controls.Add(foot);
            Filter();
            Shown += delegate { _query.Focus(); };
        }

        private static CommandItem Item(string name, string hint, Action run) { return new CommandItem { Name = name, Hint = hint, Run = run }; }

        private void Filter()
        {
            string q = (_query.Text ?? "").Trim();
            _shown = _all.Where(x => q.Length == 0 || x.Name.IndexOf(q, StringComparison.CurrentCultureIgnoreCase) >= 0 || x.Hint.IndexOf(q, StringComparison.CurrentCultureIgnoreCase) >= 0).ToList();
            _results.BeginUpdate();
            _results.Items.Clear();
            foreach (CommandItem item in _shown) _results.Items.Add(item);
            if (_results.Items.Count > 0) _results.SelectedIndex = 0;
            _results.EndUpdate();
        }

        private void OnQueryKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down && _results.Items.Count > 0) { _results.Focus(); if (_results.SelectedIndex < 0) _results.SelectedIndex = 0; e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Enter) { RunSelected(); e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Escape) Close();
        }

        private void RunSelected()
        {
            if (_results.SelectedItem == null) return;
            Action run = ((CommandItem)_results.SelectedItem).Run;
            Close();
            run();
        }
    }
}
