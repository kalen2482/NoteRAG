using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>
    /// Notion 风格就地块插入浮窗（在 OneNote 中按 Alt+/ 唤起）：
    /// 支持键盘搜索过滤、上下键选择、Enter 一键在 OneNote 光标处插入 Callout 提示框、语法高亮代码框、表格等。
    /// </summary>
    internal sealed class SlashBlockPopup : Form
    {
        private sealed class BlockOption
        {
            public string Name;
            public string Hint;
            public Action Execute;
            public override string ToString() { return Name + "   ·   " + Hint; }
        }

        private readonly Action<string> _onToast;
        private readonly TextBox _search;
        private readonly ListBox _list;
        private readonly List<BlockOption> _all;
        private List<BlockOption> _shown;

        public static void ShowNearCursor(Action<string> onToast)
        {
            SlashBlockPopup popup = new SlashBlockPopup(onToast);
            Point pt = Cursor.Position;
            Rectangle wa = Screen.FromPoint(pt).WorkingArea;
            int x = Math.Min(Math.Max(wa.Left + 8, pt.X - 40), wa.Right - popup.Width - 8);
            int y = Math.Min(Math.Max(wa.Top + 8, pt.Y + 14), wa.Bottom - popup.Height - 8);
            popup.Location = new Point(x, y);
            popup.Show();
            popup.Activate();
            popup._search.Focus();
        }

        private SlashBlockPopup(Action<string> onToast)
        {
            _onToast = onToast;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            ClientSize = Theme.Sz(380, 340);
            Padding = new Padding(1);
            BackColor = Theme.Line2;

            Panel body = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Surface };
            Controls.Add(body);

            Label header = new Label
            {
                Text = "插入 Notion 风格块（Alt+/）",
                Font = Theme.FontSmallBold,
                ForeColor = Theme.Primary,
                Location = Theme.Pt(12, 10),
                AutoSize = true
            };
            body.Controls.Add(header);

            _search = new TextBox
            {
                Font = Theme.NativePt(10, FontStyle.Regular),
                Location = Theme.Pt(12, 34),
                Size = Theme.Sz(354, 26),
                BorderStyle = BorderStyle.FixedSingle
            };
            _search.TextChanged += delegate { Filter(); };
            _search.KeyDown += OnKey;
            body.Controls.Add(_search);

            _list = new ListBox
            {
                Font = Theme.NativePt(9.5, FontStyle.Regular),
                IntegralHeight = false,
                BorderStyle = BorderStyle.None,
                BackColor = Theme.Surface,
                ForeColor = Theme.Text,
                Location = Theme.Pt(12, 68),
                Size = Theme.Sz(354, 240)
            };
            _list.DoubleClick += delegate { RunSelected(); };
            _list.KeyDown += OnKey;
            body.Controls.Add(_list);

            Label foot = new Label
            {
                Text = "↑↓ 选择 · Enter 插入 · Esc 关闭",
                Font = Theme.FontSmall,
                ForeColor = Theme.Text3,
                Location = Theme.Pt(12, 314),
                AutoSize = true
            };
            body.Controls.Add(foot);

            _all = new List<BlockOption>
            {
                Opt("💡 信息提示框（Info Callout）", "蓝色柔和背景", delegate { InsertXml(OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Info, "在此输入提示内容…"), false); }),
                Opt("⚠️ 警告提示框（Warning Callout）", "琥珀黄背景", delegate { InsertXml(OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Warning, "注意：在此输入警告事项…"), false); }),
                Opt("❗ 危险提示框（Danger Callout）", "浅红警示背景", delegate { InsertXml(OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Danger, "重要风险：在此输入说明…"), false); }),
                Opt("✅ 成功提示框（Success Callout）", "浅绿总结背景", delegate { InsertXml(OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Success, "结论：在此输入成果或要点…"), false); }),
                Opt("💻 代码框（Python 高亮）", "浅灰等宽语法着色", delegate { InsertXml(OneNoteSelectionEditor.BuildCodeBoxOe("# Python 示例\ndef hello(name):\n    return f\"Hello, {name}\"", "python"), false); }),
                Opt("💻 代码框（C# 高亮）", "浅灰等宽语法着色", delegate { InsertXml(OneNoteSelectionEditor.BuildCodeBoxOe("// C# 示例\npublic class Demo {\n    public string Name { get; set; }\n}", "csharp"), false); }),
                Opt("💻 代码框（SQL 高亮）", "浅灰等宽语法着色", delegate { InsertXml(OneNoteSelectionEditor.BuildCodeBoxOe("SELECT id, name FROM notes WHERE active = 1;", "sql"), false); }),
                Opt("💻 代码框（Bash / Shell 高亮）", "浅灰等宽语法着色", delegate { InsertXml(OneNoteSelectionEditor.BuildCodeBoxOe("#!/bin/bash\necho \"Hello OneNote\"", "bash"), false); }),
                Opt("💻 代码框（JSON 高亮）", "浅灰等宽语法着色", delegate { InsertXml(OneNoteSelectionEditor.BuildCodeBoxOe("{\n  \"name\": \"NoteRAG\",\n  \"enabled\": true\n}", "json"), false); }),
                Opt("💬 引用块（Quote）", "紫色竖条引言", delegate { InsertXml(OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Quote, "在此输入引用内容…"), false); }),
                Opt("📊 快速表格（3 列）", "带紫底表头原生表格", delegate
                {
                    List<List<string>> rows = new List<List<string>>
                    {
                        new List<string> { "事项", "负责人", "状态" },
                        new List<string> { "示例项 1", "待定", "进行中" }
                    };
                    InsertXml(OneNoteSelectionEditor.BuildTableOe(rows), false);
                }),
                Opt("➖ 水平分割线", "分隔章节内容", delegate { InsertXml(OneNoteSelectionEditor.BuildDividerOe(), false); }),
                Opt("📋 粘贴剪贴板 Markdown", "Ctrl+Shift+V 原生排版", delegate
                {
                    string clip = "";
                    try { if (Clipboard.ContainsText()) clip = Clipboard.GetText(); } catch { }
                    Task.Run(delegate
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.PasteMarkdownAtCursor(clip);
                        if (_onToast != null) _onToast(res.Message);
                    });
                }),
                Opt("📤 复制当前页为 Markdown", "Ctrl+Shift+C 反向导出", delegate
                {
                    Thread sta = new Thread(delegate()
                    {
                        MarkdownActionResult res = LiveMarkdownEngine.CopyCurrentPageAsMarkdown();
                        if (_onToast != null) _onToast(res.Message);
                    });
                    sta.SetApartmentState(ApartmentState.STA);
                    sta.IsBackground = true;
                    sta.Start();
                })
            };

            Deactivate += delegate { try { Close(); } catch { } };
            Filter();
        }

        private static BlockOption Opt(string name, string hint, Action execute)
        {
            return new BlockOption { Name = name, Hint = hint, Execute = execute };
        }

        private void InsertXml(string oeXml, bool needTodo)
        {
            Task.Run(delegate
            {
                MarkdownActionResult res = LiveMarkdownEngine.InsertBlockAtCursor(oeXml, needTodo);
                if (_onToast != null) _onToast(res.Message);
            });
        }

        private void Filter()
        {
            string q = (_search.Text ?? "").Trim();
            _shown = _all.Where(x => q.Length == 0 ||
                x.Name.IndexOf(q, StringComparison.CurrentCultureIgnoreCase) >= 0 ||
                x.Hint.IndexOf(q, StringComparison.CurrentCultureIgnoreCase) >= 0).ToList();
            _list.BeginUpdate();
            _list.Items.Clear();
            for (int i = 0; i < _shown.Count; i++) _list.Items.Add(_shown[i]);
            if (_list.Items.Count > 0) _list.SelectedIndex = 0;
            _list.EndUpdate();
        }

        private void OnKey(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { Close(); e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Enter) { RunSelected(); e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Down && _list.Items.Count > 0)
            {
                _list.SelectedIndex = Math.Min(_list.Items.Count - 1, _list.SelectedIndex + 1);
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Up && _list.Items.Count > 0)
            {
                _list.SelectedIndex = Math.Max(0, _list.SelectedIndex - 1);
                e.SuppressKeyPress = true;
            }
        }

        private void RunSelected()
        {
            BlockOption opt = _list.SelectedItem as BlockOption;
            Close();
            if (opt != null && opt.Execute != null) opt.Execute();
        }
    }
}
