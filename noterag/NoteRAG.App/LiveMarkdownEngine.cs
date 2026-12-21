using System;
using System.Collections.Generic;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace NoteRAG.App
{
    public class MarkdownActionResult
    {
        public bool Ok;
        public bool Converted;
        public string Message = "";
    }

    /// <summary>
    /// OneNote 原生 Markdown 实时与批量转换引擎 + Notion 风格快捷块生成器：
    ///   1. 行级回车即转（Enter）：# 标题 / - 列表 / 1. 有序 / - [ ] 待办 / > 引用与 Callout / --- 分割线 / ```lang 代码框 / 行内格式
    ///   2. 剪贴板 Markdown 原生粘贴（Ctrl+Shift+V 或 Ribbon 按钮）
    ///   3. 选中文字/当前段一键转换（Ctrl+Shift+M 或 Ribbon 按钮）
    ///   4. 当前页反向复制为 Markdown（Ctrl+Shift+C 或 Ribbon 按钮）
    ///   5. Notion 快捷块插入（代码高亮框 / 彩色提示框 / 漂亮表格 / 页内目录 / 合并断行 / AI 回复一键写回）
    /// </summary>
    public static class LiveMarkdownEngine
    {
        private static readonly Regex LineTriggerPattern = new Regex(
            @"^\s{0,3}(#{1,6}\s+\S|>\s?\S|[-*+]\s+\S|\d+[.)]\s+\S|[-*_]{3,}\s*$|```[\w#+\-]*\s*$|\[TOC\]\s*$|\$\$.+\$\$\s*$)" +
            @"|\*\*[^*\n]+\*\*|__[^_\n]+__|==[^=\n]+==|\+\+[^+\n]+\+\+|\[\[[^\[\]\n]+\]\]" +
            @"|(?<!\*)\*[^*\s\n][^*\n]*\*(?!\*)" +
            @"|~~[^~\n]+~~" +
            @"|`[^`\n]+`" +
            @"|\[[^\]]+\]\(https?://[^\s)]+\)",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        /// <summary>极速预检：普通中英文正文行直接返回 false，确保按回车 0 延迟透传。</summary>
        public static bool HasLineMarkdownSyntax(string line)
        {
            if (string.IsNullOrWhiteSpace(line)) return false;
            return LineTriggerPattern.IsMatch(line);
        }

        /// <summary>将单行 Markdown 转为原生 OneNote OE XML（供回车即转使用）。</summary>
        public static string ConvertLineToOeXml(string line, out bool needTodoTag, out int headingLevel)
        {
            needTodoTag = false;
            headingLevel = 0;
            if (string.IsNullOrWhiteSpace(line)) return null;

            string trimmed = line.Trim();

            Match fence = Regex.Match(trimmed, @"^```([\w#+\-]*)$");
            if (fence.Success)
            {
                string lang = fence.Groups[1].Value.Trim();
                return OneNoteSelectionEditor.BuildCodeBoxOe("// 在此输入代码…", string.IsNullOrEmpty(lang) ? "code" : lang);
            }

            Match formula = Regex.Match(trimmed, @"^\$\$(.+?)\$\$$");
            if (formula.Success)
                return OneNoteSelectionEditor.BuildFormulaBoxOe(formula.Groups[1].Value);

            if (Regex.IsMatch(trimmed, @"^([-*_])\1{2,}$"))
                return OneNoteSelectionEditor.BuildDividerOe();

            Match heading = Regex.Match(line, @"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$");
            if (heading.Success)
            {
                headingLevel = heading.Groups[1].Length;
                string html = OneNoteSelectionEditor.FormatInlineRichHtml(heading.Groups[2].Value);
                return OneNoteSelectionEditor.BuildHeadingOe(headingLevel, html);
            }

            Match todo = Regex.Match(line, @"^\s{0,3}[-*+]\s+\[([ xX])\]\s+(.+)$");
            if (todo.Success)
            {
                needTodoTag = true;
                bool done = todo.Groups[1].Value.Trim().Length > 0;
                string html = OneNoteSelectionEditor.FormatInlineRichHtml(todo.Groups[2].Value);
                return OneNoteSelectionEditor.BuildTodoOe(html, done);
            }

            Match bullet = Regex.Match(line, @"^\s{0,3}[-*+]\s+(.+)$");
            if (bullet.Success)
            {
                string html = OneNoteSelectionEditor.FormatInlineRichHtml(bullet.Groups[1].Value);
                return OneNoteSelectionEditor.BuildBulletOe(html);
            }

            Match ordered = Regex.Match(line, @"^\s{0,3}(\d+)[.)]\s+(.+)$");
            if (ordered.Success)
            {
                string numPrefix = "<span style=\"font-weight:bold;color:#6D28D9\">" + ordered.Groups[1].Value + ". </span>";
                return OneNoteSelectionEditor.BuildParagraphOe(numPrefix + OneNoteSelectionEditor.FormatInlineRichHtml(ordered.Groups[2].Value));
            }

            Match quote = Regex.Match(line, @"^\s{0,3}>\s?(.*)$");
            if (quote.Success)
            {
                string body = quote.Groups[1].Value.Trim();
                CalloutKind kind = CalloutKind.Quote;
                if (body.StartsWith("[!NOTE]", StringComparison.OrdinalIgnoreCase) || body.StartsWith("[!INFO]", StringComparison.OrdinalIgnoreCase))
                { kind = CalloutKind.Info; body = Regex.Replace(body, @"^\[!(?:NOTE|INFO)\]\s*", "", RegexOptions.IgnoreCase); }
                else if (body.StartsWith("[!TIP]", StringComparison.OrdinalIgnoreCase) || body.StartsWith("[!SUCCESS]", StringComparison.OrdinalIgnoreCase))
                { kind = CalloutKind.Success; body = Regex.Replace(body, @"^\[!(?:TIP|SUCCESS)\]\s*", "", RegexOptions.IgnoreCase); }
                else if (body.StartsWith("[!WARNING]", StringComparison.OrdinalIgnoreCase) || body.StartsWith("[!WARN]", StringComparison.OrdinalIgnoreCase))
                { kind = CalloutKind.Warning; body = Regex.Replace(body, @"^\[!(?:WARNING|WARN)\]\s*", "", RegexOptions.IgnoreCase); }
                else if (body.StartsWith("[!CAUTION]", StringComparison.OrdinalIgnoreCase) || body.StartsWith("[!DANGER]", StringComparison.OrdinalIgnoreCase))
                { kind = CalloutKind.Danger; body = Regex.Replace(body, @"^\[!(?:CAUTION|DANGER)\]\s*", "", RegexOptions.IgnoreCase); }

                return OneNoteSelectionEditor.BuildCalloutOe(kind, OneNoteSelectionEditor.FormatInlineRichHtml(body));
            }

            return OneNoteSelectionEditor.BuildParagraphOe(OneNoteSelectionEditor.FormatInlineRichHtml(line));
        }

        /// <summary>将多行 Markdown（含围栏代码块+语法高亮、GFM 表格、多行公式 $$、多行 Callout/引用、Details HTML、目录、脚注、标题、列表、待办）转为一组原生 OneNote OE XML。</summary>
        public static List<string> ConvertBlockMarkdownToOeXmls(string markdown, out bool needTodoTag, out int firstHeadingLevel)
        {
            needTodoTag = false;
            firstHeadingLevel = 0;
            List<string> result = new List<string>();
            if (string.IsNullOrEmpty(markdown)) return result;

            string[] lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            bool inCode = false;
            string codeLang = "";
            System.Text.StringBuilder codeBuf = new System.Text.StringBuilder();
            bool inMath = false;
            System.Text.StringBuilder mathBuf = new System.Text.StringBuilder();
            List<string> deferredFootnotes = new List<string>();

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                Match fence = Regex.Match(line, @"^\s*(```+|~~~+)(.*)$");
                if (inCode)
                {
                    if (fence.Success)
                    {
                        string codeText = codeBuf.ToString().TrimEnd('\n');
                        string renderedOe = null;
                        if (string.Equals(codeLang, "mermaid", StringComparison.OrdinalIgnoreCase))
                            renderedOe = MermaidDiagramRenderer.TryBuildMermaidImageOe(codeText);
                        if (string.IsNullOrEmpty(renderedOe))
                            renderedOe = OneNoteSelectionEditor.BuildCodeBoxOe(codeText, codeLang);
                        result.Add(renderedOe);
                        codeBuf.Length = 0;
                        inCode = false;
                    }
                    else codeBuf.Append(line).Append('\n');
                    continue;
                }
                if (inMath)
                {
                    if (Regex.IsMatch(line, @"^\s*\$\$\s*$"))
                    {
                        result.Add(OneNoteSelectionEditor.BuildFormulaBoxOe(mathBuf.ToString().Trim()));
                        mathBuf.Length = 0;
                        inMath = false;
                    }
                    else
                    {
                        mathBuf.Append(line).Append('\n');
                    }
                    continue;
                }
                if (fence.Success)
                {
                    inCode = true;
                    codeLang = fence.Groups[2].Value.Trim();
                    continue;
                }

                // 多行公式块（单独一行 $$ 起头）
                if (Regex.IsMatch(line, @"^\s*\$\$\s*$"))
                {
                    inMath = true;
                    mathBuf.Length = 0;
                    continue;
                }

                if (string.IsNullOrWhiteSpace(line)) continue;

                // [TOC] 目录块
                if (string.Equals(line.Trim(), "[TOC]", StringComparison.OrdinalIgnoreCase))
                {
                    string tocXml = OneNoteSelectionEditor.BuildTocCardFromMarkdown(markdown);
                    if (!string.IsNullOrEmpty(tocXml)) result.Add(tocXml);
                    continue;
                }

                // <details><summary>...</summary>...</details> 折叠块（映射为 OneNote 原生可折叠大纲）
                if (Regex.IsMatch(line, @"^\s*<details\b[^>]*>", RegexOptions.IgnoreCase))
                {
                    bool isOpen = Regex.IsMatch(line, @"<details\b[^>]*\bopen\b", RegexOptions.IgnoreCase);
                    string summaryHtml = "详细内容";
                    List<string> detailsBody = new List<string>();
                    string inlineAfterOpen = Regex.Replace(line, @"^\s*<details\b[^>]*>", "", RegexOptions.IgnoreCase).Trim();
                    List<string> rawBlock = new List<string>();
                    if (!string.IsNullOrEmpty(inlineAfterOpen)) rawBlock.Add(inlineAfterOpen);
                    bool foundEnd = Regex.IsMatch(line, @"</details\s*>", RegexOptions.IgnoreCase);
                    while (!foundEnd && i + 1 < lines.Length)
                    {
                        string nx = lines[++i];
                        if (Regex.IsMatch(nx, @"</details\s*>", RegexOptions.IgnoreCase))
                        {
                            string beforeClose = Regex.Replace(nx, @"</details\s*>.*$", "", RegexOptions.IgnoreCase).Trim();
                            if (!string.IsNullOrEmpty(beforeClose)) rawBlock.Add(beforeClose);
                            foundEnd = true;
                            break;
                        }
                        rawBlock.Add(nx);
                    }
                    for (int d = 0; d < rawBlock.Count; d++)
                    {
                        string dl = rawBlock[d].Trim();
                        if (string.IsNullOrEmpty(dl)) continue;
                        Match sm = Regex.Match(dl, @"^<summary\b[^>]*>([\s\S]*?)</summary\s*>$", RegexOptions.IgnoreCase);
                        if (sm.Success)
                        {
                            summaryHtml = OneNoteSelectionEditor.FormatInlineRichHtml(sm.Groups[1].Value.Trim());
                            continue;
                        }
                        string cleanLine = Regex.Replace(dl, @"</?(?:summary|details|p|div)\b[^>]*>", "", RegexOptions.IgnoreCase).Trim();
                        if (!string.IsNullOrEmpty(cleanLine))
                            detailsBody.Add(OneNoteSelectionEditor.FormatInlineRichHtml(cleanLine));
                    }
                    result.Add(OneNoteSelectionEditor.BuildDetailsBoxOe(summaryHtml, detailsBody, isOpen));
                    continue;
                }

                // 脚注定义 [^id]: 内容（汇总至文档末尾分隔线下方，与 MarkDesk 一致）
                Match fn = Regex.Match(line, @"^\s*\[\^([^\[\]\n]+)\]:\s*(.+)$");
                if (fn.Success)
                {
                    deferredFootnotes.Add(OneNoteSelectionEditor.BuildFootnoteOe(
                        fn.Groups[1].Value.Trim(),
                        OneNoteSelectionEditor.FormatInlineRichHtml(fn.Groups[2].Value.Trim())));
                    continue;
                }

                // 合并连续的引用 / 多行 Callout 提示块（例如 `> [!TIP]\n> 正文` 合并成同一个提示卡片）
                Match quoteStart = Regex.Match(line, @"^\s{0,3}>\s?(.*)$");
                if (quoteStart.Success)
                {
                    List<string> qLines = new List<string>();
                    qLines.Add(quoteStart.Groups[1].Value.Trim());
                    while (i + 1 < lines.Length)
                    {
                        Match qNext = Regex.Match(lines[i + 1], @"^\s{0,3}>\s?(.*)$");
                        if (!qNext.Success) break;
                        i++;
                        qLines.Add(qNext.Groups[1].Value.Trim());
                    }

                    CalloutKind kind = CalloutKind.Quote;
                    string firstBody = qLines[0];
                    bool hadTag = false;
                    if (firstBody.StartsWith("[!NOTE]", StringComparison.OrdinalIgnoreCase) || firstBody.StartsWith("[!INFO]", StringComparison.OrdinalIgnoreCase))
                    { kind = CalloutKind.Info; firstBody = Regex.Replace(firstBody, @"^\[!(?:NOTE|INFO)\]\s*", "", RegexOptions.IgnoreCase); hadTag = true; }
                    else if (firstBody.StartsWith("[!TIP]", StringComparison.OrdinalIgnoreCase) || firstBody.StartsWith("[!SUCCESS]", StringComparison.OrdinalIgnoreCase))
                    { kind = CalloutKind.Success; firstBody = Regex.Replace(firstBody, @"^\[!(?:TIP|SUCCESS)\]\s*", "", RegexOptions.IgnoreCase); hadTag = true; }
                    else if (firstBody.StartsWith("[!WARNING]", StringComparison.OrdinalIgnoreCase) || firstBody.StartsWith("[!WARN]", StringComparison.OrdinalIgnoreCase))
                    { kind = CalloutKind.Warning; firstBody = Regex.Replace(firstBody, @"^\[!(?:WARNING|WARN)\]\s*", "", RegexOptions.IgnoreCase); hadTag = true; }
                    else if (firstBody.StartsWith("[!CAUTION]", StringComparison.OrdinalIgnoreCase) || firstBody.StartsWith("[!DANGER]", StringComparison.OrdinalIgnoreCase))
                    { kind = CalloutKind.Danger; firstBody = Regex.Replace(firstBody, @"^\[!(?:CAUTION|DANGER)\]\s*", "", RegexOptions.IgnoreCase); hadTag = true; }
                    qLines[0] = firstBody;

                    List<string> htmlLines = new List<string>();
                    for (int q = 0; q < qLines.Count; q++)
                    {
                        string rawQ = qLines[q];
                        if (q == 0 && hadTag && string.IsNullOrWhiteSpace(rawQ) && qLines.Count > 1)
                            continue;
                        if (string.IsNullOrWhiteSpace(rawQ))
                        {
                            if (htmlLines.Count > 0 && q < qLines.Count - 1) htmlLines.Add("");
                            continue;
                        }
                        htmlLines.Add(OneNoteSelectionEditor.FormatInlineRichHtml(rawQ));
                    }
                    result.Add(OneNoteSelectionEditor.BuildCalloutOe(kind, htmlLines));
                    continue;
                }

                if (line.IndexOf('|') >= 0 && i + 1 < lines.Length && MarkdownToHtml.IsTableSeparatorLine(lines[i + 1]))
                {
                    List<string> sepCells = MarkdownToHtml.SplitTableCells(lines[i + 1]);
                    List<string> alignments = new List<string>();
                    for (int c = 0; c < sepCells.Count; c++)
                    {
                        string sc = (sepCells[c] ?? "").Trim();
                        bool leftColon = sc.StartsWith(":");
                        bool rightColon = sc.EndsWith(":");
                        alignments.Add((leftColon && rightColon) ? "center" : (rightColon ? "right" : "left"));
                    }
                    List<List<string>> rows = new List<List<string>>();
                    rows.Add(MarkdownToHtml.SplitTableCells(line));
                    i++;
                    while (i + 1 < lines.Length && lines[i + 1].IndexOf('|') >= 0 && !string.IsNullOrWhiteSpace(lines[i + 1]))
                        rows.Add(MarkdownToHtml.SplitTableCells(lines[++i]));
                    string tblXml = OneNoteSelectionEditor.BuildTableOe(rows, alignments);
                    if (!string.IsNullOrEmpty(tblXml)) result.Add(tblXml);
                    continue;
                }

                Match nested = Regex.Match(line, @"^(\s{2,}|\t+)(?:([-+*])|(\d+)[.)])\s+(.+)$");
                if (nested.Success)
                {
                    int spaces = nested.Groups[1].Value.Replace("\t", "  ").Length;
                    int lvl = Math.Max(1, spaces / 2);
                    string indent = new string('\u00A0', lvl * 4);
                    string body = nested.Groups[4].Value;
                    Match nt = Regex.Match(body, @"^\[([ xX])\]\s+(.+)$");
                    string marker = nt.Success ? (nt.Groups[1].Value.Trim().Length == 0 ? "☐ " : "☑ ")
                        : (nested.Groups[3].Success ? (nested.Groups[3].Value + ". ") : "◦ ");
                    string textBody = nt.Success ? nt.Groups[2].Value : body;
                    result.Add(OneNoteSelectionEditor.BuildParagraphOe(indent + marker + OneNoteSelectionEditor.FormatInlineRichHtml(textBody)));
                    continue;
                }

                // 独立图片行或列表包裹的图片行（例如 `- ![示例占位图](https://...)`）直接嵌入 OneNote 原生图片
                Match imgLine = Regex.Match(line, @"^\s*(?:[-*+]\s+)?!\[([^\]]*)\]\(([^)\s]+)(?:\s+""[^""]*"")?\)\s*$");
                if (imgLine.Success)
                {
                    string imgOe = OneNoteSelectionEditor.TryBuildImageOeFromSource(imgLine.Groups[2].Value, imgLine.Groups[1].Value);
                    if (!string.IsNullOrEmpty(imgOe))
                    {
                        result.Add(imgOe);
                        continue;
                    }
                }

                bool lineTodo;
                int lineH;
                string oe = ConvertLineToOeXml(line, out lineTodo, out lineH);
                if (!string.IsNullOrEmpty(oe))
                {
                    if (lineTodo) needTodoTag = true;
                    if (lineH > 0 && firstHeadingLevel == 0) firstHeadingLevel = lineH;
                    result.Add(oe);
                }
            }

            if (deferredFootnotes.Count > 0)
            {
                if (result.Count > 0) result.Add(OneNoteSelectionEditor.BuildDividerOe());
                result.AddRange(deferredFootnotes);
            }

            if (inCode && codeBuf.Length > 0)
                result.Add(OneNoteSelectionEditor.BuildCodeBoxOe(codeBuf.ToString().TrimEnd('\n'), codeLang));
            if (inMath && mathBuf.Length > 0)
                result.Add(OneNoteSelectionEditor.BuildFormulaBoxOe(mathBuf.ToString().Trim()));

            return result;
        }

        // ---- 高层业务动作（支持本地活实例直调与右侧栏管道调用）----

        public static MarkdownActionResult TryConvertCurrentLineOnEnter()
        {
            MarkdownActionResult r = new MarkdownActionResult();
            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (!ctx.Ok || ctx.SelectedObjectIds.Count != 1 || string.IsNullOrWhiteSpace(ctx.CurrentLineRawText))
                return r;
            if (string.Equals(ctx.CurrentLineRawText.Trim(), "[TOC]", StringComparison.OrdinalIgnoreCase))
                return InsertPageToc();

            if (!HasLineMarkdownSyntax(ctx.CurrentLineRawText))
                return r;

            bool needTodo;
            int headingLvl;
            string oe = ConvertLineToOeXml(ctx.CurrentLineRawText, out needTodo, out headingLvl);
            if (string.IsNullOrEmpty(oe)) return r;

            string updatedXml = OneNoteSelectionEditor.ReplaceOesWithElements(
                ctx.PageXml,
                new List<string> { ctx.CursorObjectId },
                new List<string> { oe },
                true,
                needTodo,
                headingLvl);

            string err;
            if (OneNoteSelectionEditor.UpdatePageXml(updatedXml, out err))
            {
                r.Ok = true;
                r.Converted = true;
                r.Message = "⚡ 已自动转为 OneNote 原生排版";
            }
            else
            {
                r.Message = err;
            }
            return r;
        }

        public static MarkdownActionResult PasteMarkdownAtCursor(string clipboardText)
        {
            MarkdownActionResult r = new MarkdownActionResult();
            if (string.IsNullOrWhiteSpace(clipboardText))
            {
                r.Message = "剪贴板没有可粘贴的文本";
                return r;
            }
            return InsertMarkdownToActivePageLocal(clipboardText);
        }

        /// <summary>供右侧栏「⬅ 插入到笔记」或 Connect.dll 直接调用：若当前有光标则插在光标处（保留光标行已有文字），否则追加到当前页底部。</summary>
        public static MarkdownActionResult InsertMarkdownToActivePage(string markdown)
        {
            if (!ComGitHolder.HasRegisteredApp)
            {
                BridgeResponse br = OneNoteBridge.Call(new BridgeRequest { Action = "insert_markdown", Markdown = markdown }, 250);
                if (br != null)
                {
                    return new MarkdownActionResult { Ok = br.Ok, Converted = br.Ok, Message = br.Message ?? "" };
                }
            }
            return InsertMarkdownToActivePageLocal(markdown);
        }

        public static MarkdownActionResult InsertMarkdownToActivePageLocal(string markdown)
        {
            MarkdownActionResult r = new MarkdownActionResult();
            if (string.IsNullOrWhiteSpace(markdown))
            {
                r.Message = "没有可插入的内容";
                return r;
            }

            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (string.IsNullOrEmpty(ctx.PageXml))
            {
                // 如果无选区但能拿到活动页完整 XML，仍然支持追加到页面底部
                OneNoteCurrentPage cur = OneNoteComService.GetCurrentPageLocal();
                if (!cur.Ok || string.IsNullOrEmpty(cur.PageId))
                {
                    r.Message = string.IsNullOrEmpty(ctx.Error) ? "请先在 OneNote 中打开一个笔记页面" : ctx.Error;
                    return r;
                }
                object app = null;
                bool rel = false;
                try
                {
                    app = OneNoteSelectionEditor.AcquireOneNoteApp(out rel);
                    if (app != null) ctx.PageXml = OneNoteSelectionEditor.InvokeGetPageContent(app, cur.PageId, 0);
                }
                finally
                {
                    if (rel && app != null && System.Runtime.InteropServices.Marshal.IsComObject(app))
                        try { System.Runtime.InteropServices.Marshal.ReleaseComObject(app); } catch { }
                }
                if (string.IsNullOrEmpty(ctx.PageXml))
                {
                    r.Message = "未能读取当前 OneNote 页面内容";
                    return r;
                }
            }

            bool needTodo;
            int headingLvl;
            List<string> oes = ConvertBlockMarkdownToOeXmls(markdown, out needTodo, out headingLvl);
            if (oes.Count == 0)
            {
                r.Message = "未解析到可写入的内容";
                return r;
            }

            if (ctx.Ok && ctx.IsSingleCursor && !string.IsNullOrWhiteSpace(ctx.CurrentLineRawText))
            {
                oes.Insert(0, OneNoteSelectionEditor.BuildParagraphOe(
                    OneNoteSelectionEditor.FormatInlineRichHtml(ctx.CurrentLineRawText)));
            }

            string updatedXml = OneNoteSelectionEditor.ReplaceOesWithElements(
                ctx.PageXml, ctx.Ok ? ctx.SelectedObjectIds : null, oes, true, needTodo, headingLvl);

            string err;
            if (OneNoteSelectionEditor.UpdatePageXml(updatedXml, out err))
            {
                r.Ok = true;
                r.Converted = true;
                r.Message = "✓ 已以原生排版插入到 OneNote（共 " + oes.Count + " 块）";
            }
            else
            {
                r.Message = "写入 OneNote 失败：" + err;
            }
            return r;
        }

        public static MarkdownActionResult ConvertSelectionOrPage()
        {
            MarkdownActionResult r = new MarkdownActionResult();
            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (!ctx.Ok || string.IsNullOrWhiteSpace(ctx.SelectedRawText))
            {
                r.Message = "请先在 OneNote 中选中要转换的 Markdown 段落（或将光标放在该行）";
                return r;
            }

            bool needTodo;
            int headingLvl;
            List<string> oes = ConvertBlockMarkdownToOeXmls(ctx.SelectedRawText, out needTodo, out headingLvl);
            if (oes.Count == 0)
            {
                r.Message = "未检测到可转换的 Markdown 内容";
                return r;
            }

            string updatedXml = OneNoteSelectionEditor.ReplaceOesWithElements(
                ctx.PageXml, ctx.SelectedObjectIds, oes, false, needTodo, headingLvl);

            string err;
            if (OneNoteSelectionEditor.UpdatePageXml(updatedXml, out err))
            {
                r.Ok = true;
                r.Converted = true;
                r.Message = "⚡ 已将所选 Markdown 转为 OneNote 原生排版";
            }
            else
            {
                r.Message = "转换写回失败：" + err;
            }
            return r;
        }

        public static MarkdownActionResult CopyCurrentPageAsMarkdown()
        {
            MarkdownActionResult r = new MarkdownActionResult();
            OneNoteCurrentPage page = ComGitHolder.HasRegisteredApp
                ? OneNoteComService.GetCurrentPageLocal()
                : OneNoteComService.GetCurrentPage();
            if (!page.Ok || string.IsNullOrWhiteSpace(page.Markdown))
            {
                r.Message = string.IsNullOrEmpty(page.Error) ? "当前 OneNote 页面为空" : page.Error;
                return r;
            }
            try
            {
                Clipboard.SetText(page.Markdown);
                r.Ok = true;
                r.Converted = true;
                r.Message = "📤 已将《" + (page.Title ?? "当前页") + "》复制为干净 Markdown";
            }
            catch (Exception ex) { r.Message = "写入剪贴板失败：" + ex.Message; }
            return r;
        }

        public static MarkdownActionResult InsertBlockAtCursor(string oeXml, bool needTodoTag)
        {
            MarkdownActionResult r = new MarkdownActionResult();
            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (string.IsNullOrEmpty(ctx.PageXml))
            {
                r.Message = string.IsNullOrEmpty(ctx.Error) ? "请先打开一个 OneNote 页面" : ctx.Error;
                return r;
            }

            List<string> oes = new List<string> { oeXml };
            string updatedXml = OneNoteSelectionEditor.InsertElementsAfterAnchor(
                ctx.PageXml, ctx.Ok ? ctx.SelectedObjectIds : null, oes, true, needTodoTag);

            string err;
            if (OneNoteSelectionEditor.UpdatePageXml(updatedXml, out err))
            {
                r.Ok = true;
                r.Converted = true;
                r.Message = "✓ 已插入组件到当前 OneNote 页面";
            }
            else
            {
                r.Message = "插入失败：" + err;
            }
            return r;
        }

        public static MarkdownActionResult InsertCodeSampleBox(string lang)
        {
            string sample = "// 在此输入代码…";
            string l = (lang ?? "python").ToLowerInvariant();
            if (l == "python") sample = "def process_data(items):\n    \"\"\"在此编写 Python 逻辑\"\"\"\n    return [x for x in items if x]";
            else if (l == "sql") sample = "SELECT id, title, updated_at\nFROM notes\nWHERE status = 'active'\nORDER BY updated_at DESC;";
            else if (l == "javascript" || l == "typescript") sample = "async function fetchSummary(pageId) {\n  const res = await fetch(`/api/pages/${pageId}`);\n  return await res.json();\n}";
            else if (l == "csharp") sample = "public async Task<string> RunAsync()\n{\n    return await Task.FromResult(\"OK\");\n}";
            else if (l == "bash") sample = "#!/usr/bin/env bash\ndocker compose up -d --build";
            else if (l == "json") sample = "{\n  \"name\": \"NoteRAG\",\n  \"version\": \"1.0.0\",\n  \"enabled\": true\n}";
            else if (l == "mermaid") sample = "flowchart TD\n    A[收集笔记] --> B[本地向量索引]\n    B --> C[AI 问答与写回]";
            return InsertBlockAtCursor(OneNoteSelectionEditor.BuildCodeBoxOe(sample, l), false);
        }

        public static MarkdownActionResult InsertFormulaSampleBox()
        {
            return InsertBlockAtCursor(OneNoteSelectionEditor.BuildFormulaBoxOe("E = mc^2   |   Score(q, d) = cos(v_q, v_d)"), false);
        }

        public static MarkdownActionResult InsertDividerLine()
        {
            return InsertBlockAtCursor(OneNoteSelectionEditor.BuildDividerOe(), false);
        }

        public static MarkdownActionResult InsertStyledTable()
        {
            return InsertStyledTablePreset(3, 3);
        }

        public static MarkdownActionResult InsertStyledTablePreset(int rowCount, int colCount)
        {
            List<List<string>> rows = new List<List<string>>();
            if (rowCount == 2 && colCount == 2)
            {
                rows.Add(new List<string> { "项目 / 术语", "说明与备注" });
                rows.Add(new List<string> { "核心项 1", "补充详细说明" });
                rows.Add(new List<string> { "核心项 2", "补充详细说明" });
                rows.Add(new List<string> { "核心项 3", "补充详细说明" });
            }
            else if (rowCount >= 4 && colCount >= 4)
            {
                rows.Add(new List<string> { "维度", "方案 A", "方案 B", "结论" });
                rows.Add(new List<string> { "成本 / 复杂度", "低", "中", "优先 A" });
                rows.Add(new List<string> { "性能 / 体验", "高", "高", "持平" });
                rows.Add(new List<string> { "风险 / 备注", "可控", "需评估", "待确认" });
            }
            else
            {
                rows.Add(new List<string> { "模块 / 事项", "关键说明", "当前状态" });
                rows.Add(new List<string> { "核心方案", "补充关键结论或参数", "进行中" });
                rows.Add(new List<string> { "验收标准", "补充测试与上线要求", "待确认" });
            }
            return InsertBlockAtCursor(OneNoteSelectionEditor.BuildTableOe(rows), false);
        }

        /// <summary>参考 MarkDesk 工具栏：对当前光标行或选中段落一键应用原生 Markdown 格式。</summary>
        public static MarkdownActionResult ApplyQuickFormat(string formatKind)
        {
            MarkdownActionResult r = new MarkdownActionResult();
            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (string.IsNullOrEmpty(ctx.PageXml))
            {
                r.Message = string.IsNullOrEmpty(ctx.Error) ? "请先打开一个 OneNote 页面" : ctx.Error;
                return r;
            }

            string text = (ctx.Ok && !string.IsNullOrWhiteSpace(ctx.SelectedRawText))
                ? ctx.SelectedRawText.Trim()
                : "";
            if (string.IsNullOrEmpty(text))
            {
                if (formatKind == "h1") text = "一级标题";
                else if (formatKind == "h2") text = "二级标题";
                else if (formatKind == "h3") text = "三级标题";
                else if (formatKind == "highlight") text = "重点高亮内容";
                else if (formatKind == "inline_code") text = "code_snippet";
                else if (formatKind == "strike") text = "已划掉内容";
                else if (formatKind == "quote") text = "在此输入引用摘录…";
                else if (formatKind == "todo") text = "待办事项";
                else if (formatKind == "bullet") text = "列表项";
                else if (formatKind == "numbered") text = "步骤一";
            }

            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            List<string> oes = new List<string>();
            bool needTodo = false;
            int headingLvl = 0;

            for (int i = 0; i < lines.Length; i++)
            {
                string ln = lines[i].Trim();
                if (string.IsNullOrEmpty(ln)) continue;
                string clean = Regex.Replace(ln, @"^(?:#{1,6}\s+|[-*+]\s+(?:\[[ xX]\]\s+)?|\d+[.)]\s+|>\s*)", "");
                if (formatKind == "h1") { headingLvl = 1; oes.Add(OneNoteSelectionEditor.BuildHeadingOe(1, OneNoteSelectionEditor.FormatInlineRichHtml(clean))); }
                else if (formatKind == "h2") { headingLvl = 2; oes.Add(OneNoteSelectionEditor.BuildHeadingOe(2, OneNoteSelectionEditor.FormatInlineRichHtml(clean))); }
                else if (formatKind == "h3") { headingLvl = 3; oes.Add(OneNoteSelectionEditor.BuildHeadingOe(3, OneNoteSelectionEditor.FormatInlineRichHtml(clean))); }
                else if (formatKind == "highlight") oes.Add(OneNoteSelectionEditor.BuildParagraphOe("<span style=\"background:#FEF08A;color:#1E293B\">" + OneNoteSelectionEditor.FormatInlineRichHtml(clean) + "</span>"));
                else if (formatKind == "inline_code") oes.Add(OneNoteSelectionEditor.BuildParagraphOe("<span style=\"font-family:Consolas,monospace;font-size:10pt;background:#F1F1F5;color:#B52A5B\">&nbsp;" + System.Net.WebUtility.HtmlEncode(clean) + "&nbsp;</span>"));
                else if (formatKind == "strike") oes.Add(OneNoteSelectionEditor.BuildParagraphOe("<span style=\"text-decoration:line-through;color:#64748B\">" + OneNoteSelectionEditor.FormatInlineRichHtml(clean) + "</span>"));
                else if (formatKind == "quote") oes.Add(OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Quote, OneNoteSelectionEditor.FormatInlineRichHtml(clean)));
                else if (formatKind == "todo") { needTodo = true; oes.Add(OneNoteSelectionEditor.BuildTodoOe(OneNoteSelectionEditor.FormatInlineRichHtml(clean), false)); }
                else if (formatKind == "bullet") oes.Add(OneNoteSelectionEditor.BuildBulletOe(OneNoteSelectionEditor.FormatInlineRichHtml(clean)));
                else if (formatKind == "numbered") oes.Add(OneNoteSelectionEditor.BuildParagraphOe("<span style=\"font-weight:bold;color:#6D28D9\">" + (i + 1) + ". </span>" + OneNoteSelectionEditor.FormatInlineRichHtml(clean)));
            }
            if (oes.Count == 0) return r;

            string updatedXml = (ctx.Ok && !string.IsNullOrWhiteSpace(ctx.SelectedRawText))
                ? OneNoteSelectionEditor.ReplaceOesWithElements(ctx.PageXml, ctx.SelectedObjectIds, oes, false, needTodo, headingLvl)
                : OneNoteSelectionEditor.InsertElementsAfterAnchor(ctx.PageXml, ctx.Ok ? ctx.SelectedObjectIds : null, oes, true, needTodo);

            string err;
            if (OneNoteSelectionEditor.UpdatePageXml(updatedXml, out err))
            {
                r.Ok = true;
                r.Converted = true;
                r.Message = "✓ 已应用 Markdown 格式";
            }
            else r.Message = "格式化失败：" + err;
            return r;
        }

        public static MarkdownActionResult InsertPageToc()
        {
            MarkdownActionResult r = new MarkdownActionResult();
            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (string.IsNullOrEmpty(ctx.PageXml) || string.IsNullOrEmpty(ctx.PageId))
            {
                r.Message = string.IsNullOrEmpty(ctx.Error) ? "请先打开一个 OneNote 页面" : ctx.Error;
                return r;
            }

            object app = null;
            bool rel = false;
            try
            {
                app = OneNoteSelectionEditor.AcquireOneNoteApp(out rel);
                int count;
                string tocOe = OneNoteSelectionEditor.BuildTocCardFromPageXml(ctx.PageXml, delegate(string oid)
                {
                    return OneNoteSelectionEditor.TryGetObjectHyperlink(app, ctx.PageId, oid);
                }, out count);

                if (count == 0 || string.IsNullOrEmpty(tocOe))
                {
                    r.Message = "当前页面还没有标题段落（可先敲 # 标题 回车创建章节后再生成目录）";
                    return r;
                }

                string updated = OneNoteSelectionEditor.PrependElementToPageTop(ctx.PageXml, tocOe);
                string err;
                if (OneNoteSelectionEditor.UpdatePageXml(updated, out err))
                {
                    r.Ok = true;
                    r.Converted = true;
                    r.Message = "📑 已在页面顶部生成目录（共收录 " + count + " 个章节标题）";
                }
                else r.Message = "生成目录失败：" + err;
            }
            finally
            {
                if (rel && app != null && System.Runtime.InteropServices.Marshal.IsComObject(app))
                    try { System.Runtime.InteropServices.Marshal.ReleaseComObject(app); } catch { }
            }
            return r;
        }

        public static MarkdownActionResult MergeBrokenLines()
        {
            MarkdownActionResult r = new MarkdownActionResult();
            SelectionContext ctx = OneNoteSelectionEditor.ReadSelectionContext();
            if (!ctx.Ok || ctx.SelectedObjectIds.Count < 2 || string.IsNullOrWhiteSpace(ctx.SelectedRawText))
            {
                r.Message = "请先在 OneNote 中选中需要合并的多行断行文字（至少 2 行）";
                return r;
            }

            List<string> merged = OneNoteSelectionEditor.MergeBrokenParagraphsToOes(ctx.SelectedRawText);
            if (merged.Count == 0)
            {
                r.Message = "选区中没有可合并的文本";
                return r;
            }

            string updated = OneNoteSelectionEditor.ReplaceOesWithElements(
                ctx.PageXml, ctx.SelectedObjectIds, merged, false, false, 0);
            string err;
            if (OneNoteSelectionEditor.UpdatePageXml(updated, out err))
            {
                r.Ok = true;
                r.Converted = true;
                r.Message = "🧹 已将 " + ctx.SelectedObjectIds.Count + " 行碎断行智能合并为 " + merged.Count + " 段";
            }
            else r.Message = "合并断行失败：" + err;
            return r;
        }
    }
}
