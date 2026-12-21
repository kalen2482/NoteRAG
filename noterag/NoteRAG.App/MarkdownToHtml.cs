using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace NoteRAG.App
{
    public class MarkdownConversionResult
    {
        public string Html = "";
        public List<string> Warnings = new List<string>();
    }

    /// <summary>
    /// 将常用 Markdown 转成可预览 / 可粘贴到 OneNote 的 HTML，并报告不支持或有损的语法项。
    /// 支持：标题、段落、粗/斜/删除线/行内代码、链接、本地与网络图片、多级嵌套列表、任务列表、
    /// 引用、围栏代码块、GFM 表格、分隔线。
    /// </summary>
    internal static class MarkdownToHtml
    {
        public static string Convert(string markdown)
        {
            return ConvertWithReport(markdown, null).Html;
        }

        public static MarkdownConversionResult ConvertWithReport(string markdown, string baseDir)
        {
            MarkdownConversionResult result = new MarkdownConversionResult();
            HashSet<string> warned = new HashSet<string>(StringComparer.Ordinal);
            Action<string> addWarning = delegate(string w)
            {
                if (!string.IsNullOrEmpty(w) && warned.Add(w)) result.Warnings.Add(w);
            };

            if (markdown == null) markdown = "";
            string[] lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            StringBuilder html = new StringBuilder();
            StringBuilder paragraph = new StringBuilder();
            Stack<ListFrame> listStack = new Stack<ListFrame>();
            bool quote = false;
            bool code = false;
            string codeLang = "";
            StringBuilder codeText = new StringBuilder();

            Action flushParagraph = delegate
            {
                if (paragraph.Length == 0) return;
                html.Append("<p>").Append(Inline(paragraph.ToString(), baseDir, addWarning)).Append("</p>\n");
                paragraph.Length = 0;
            };
            Action closeAllLists = delegate
            {
                while (listStack.Count > 0)
                {
                    ListFrame top = listStack.Pop();
                    html.Append(top.Ordered ? "</ol>\n" : "</ul>\n");
                }
            };
            Action closeQuote = delegate { if (quote) { html.Append("</blockquote>\n"); quote = false; } };

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                Match fence = Regex.Match(line, @"^\s*(```+|~~~+)(.*)$");
                if (code)
                {
                    if (fence.Success)
                    {
                        string cls = Regex.IsMatch(codeLang, @"^[\w+-]+$") ? " class=\"language-" + WebUtility.HtmlEncode(codeLang) + "\"" : "";
                        html.Append("<pre><code").Append(cls).Append(">").Append(WebUtility.HtmlEncode(codeText.ToString().TrimEnd('\n'))).Append("</code></pre>\n");
                        codeText.Length = 0;
                        code = false;
                    }
                    else codeText.Append(line).Append('\n');
                    continue;
                }
                if (fence.Success)
                {
                    flushParagraph(); closeAllLists(); closeQuote();
                    code = true; codeLang = fence.Groups[2].Value.Trim();
                    if (string.Equals(codeLang, "mermaid", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(codeLang, "plantuml", StringComparison.OrdinalIgnoreCase))
                        addWarning("图表代码块（" + codeLang + "）将作为纯代码文本保留，无法渲染为图形");
                    continue;
                }

                if (String.IsNullOrWhiteSpace(line))
                {
                    flushParagraph(); closeAllLists(); closeQuote();
                    continue;
                }

                // 检测不支持的块级语法并记录提示
                if (Regex.IsMatch(line, @"^\s*\$\$"))
                    addWarning("LaTeX 块级公式（$$...$$）将按原文文本保留");
                if (Regex.IsMatch(line, @"^\s*\[\^[^\]]+\]:"))
                    addWarning("脚注定义（[^id]:）在 OneNote 中无原生对应，将按普通文本保留");
                if (Regex.IsMatch(line, @"^\s*<(?:div|span|iframe|script|style|table)\b", RegexOptions.IgnoreCase))
                    addWarning("原始 HTML 标签出于安全原因会按纯文本转义");

                if (line.IndexOf('|') >= 0 && i + 1 < lines.Length && IsTableSeparatorLine(lines[i + 1]))
                {
                    flushParagraph(); closeAllLists(); closeQuote();
                    List<string> headers = SplitTableCells(line);
                    html.Append("<table><thead><tr>");
                    foreach (string cell in headers) html.Append("<th>").Append(Inline(cell, baseDir, addWarning)).Append("</th>");
                    html.Append("</tr></thead><tbody>\n");
                    i++;
                    while (i + 1 < lines.Length && lines[i + 1].IndexOf('|') >= 0 && !String.IsNullOrWhiteSpace(lines[i + 1]))
                    {
                        List<string> cells = SplitTableCells(lines[++i]);
                        html.Append("<tr>");
                        for (int c = 0; c < headers.Count; c++) html.Append("<td>").Append(Inline(c < cells.Count ? cells[c] : "", baseDir, addWarning)).Append("</td>");
                        html.Append("</tr>\n");
                    }
                    html.Append("</tbody></table>\n");
                    continue;
                }

                Match heading = Regex.Match(line, @"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$");
                if (heading.Success)
                {
                    flushParagraph(); closeAllLists(); closeQuote();
                    int level = heading.Groups[1].Length;
                    string headingText = heading.Groups[2].Value;
                    html.Append("<h").Append(level).Append(" id=\"").Append(WebUtility.HtmlEncode(MakeAnchor(headingText))).Append("\">")
                        .Append(Inline(headingText, baseDir, addWarning)).Append("</h").Append(level).Append(">\n");
                    continue;
                }

                if (Regex.IsMatch(line, @"^\s{0,3}([-*_])\1\1+\s*$"))
                {
                    flushParagraph(); closeAllLists(); closeQuote(); html.Append("<hr />\n"); continue;
                }

                Match quoteLine = Regex.Match(line, @"^\s{0,3}>\s?(.*)$");
                if (quoteLine.Success)
                {
                    flushParagraph(); closeAllLists();
                    if (!quote) { html.Append("<blockquote>\n"); quote = true; }
                    html.Append("<p>").Append(Inline(quoteLine.Groups[1].Value, baseDir, addWarning)).Append("</p>\n"); continue;
                }

                // 支持任意层级的嵌套有序/无序列表
                Match item = Regex.Match(line, @"^(\s*)(?:([-+*])|(\d+)[.)])\s+(.+)$");
                if (item.Success)
                {
                    flushParagraph(); closeQuote();
                    int indent = item.Groups[1].Value.Replace("\t", "  ").Length;
                    bool ordered = item.Groups[3].Success;

                    while (listStack.Count > 0 && listStack.Peek().Indent > indent)
                    {
                        ListFrame popped = listStack.Pop();
                        html.Append(popped.Ordered ? "</ol>\n" : "</ul>\n");
                    }
                    if (listStack.Count > 0 && listStack.Peek().Indent == indent && listStack.Peek().Ordered != ordered)
                    {
                        ListFrame popped = listStack.Pop();
                        html.Append(popped.Ordered ? "</ol>\n" : "</ul>\n");
                    }
                    if (listStack.Count == 0 || listStack.Peek().Indent < indent)
                    {
                        listStack.Push(new ListFrame { Indent = indent, Ordered = ordered });
                        html.Append(ordered ? "<ol>\n" : "<ul>\n");
                    }

                    string task = Regex.Replace(item.Groups[4].Value, @"^\[([ xX])\]\s*",
                        delegate(Match m) { return m.Groups[1].Value.Trim().Length == 0 ? "☐ " : "☑ "; });
                    html.Append("<li>").Append(Inline(task, baseDir, addWarning)).Append("</li>\n");
                    continue;
                }

                closeAllLists(); closeQuote();
                if (paragraph.Length > 0) paragraph.Append("<br />");
                paragraph.Append(line);
            }

            if (code) html.Append("<pre><code>").Append(WebUtility.HtmlEncode(codeText.ToString().TrimEnd('\n'))).Append("</code></pre>\n");
            flushParagraph(); closeAllLists(); closeQuote();

            result.Html = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"><meta http-equiv=\"X-UA-Compatible\" content=\"IE=edge\">" +
                "<style>body{font-family:'Segoe UI','Microsoft YaHei',Arial,sans-serif;font-size:11pt;line-height:1.6;color:#26262B;margin:14px;}" +
                "h1,h2,h3,h4{color:#4A0F6B;margin:14px 0 6px;}h1{font-size:18pt;border-bottom:1px solid #ECECF1;padding-bottom:4px;}h2{font-size:14pt;}h3{font-size:12pt;}" +
                "pre{background:#F4F4F6;padding:10px 12px;border-radius:6px;white-space:pre-wrap;border:1px solid #ECECF1;}" +
                "code{font-family:Consolas,monospace;background:#F4F4F6;padding:1px 4px;border-radius:3px;}pre code{background:none;padding:0;}" +
                "blockquote{border-left:3px solid #7719AA;margin:8px 0;padding:4px 12px;color:#55555F;background:#FAF7FC;}" +
                "table{border-collapse:collapse;margin:8px 0;}td,th{border:1px solid #DCDCE4;padding:5px 10px;}th{background:#F4EBFA;color:#4A0F6B;}" +
                "ul,ol{margin:4px 0 4px 20px;padding-left:14px;}a{color:#7719AA;}img{max-width:100%;height:auto;border-radius:4px;margin:6px 0;}</style>" +
                "</head><body>" + html + "</body></html>";
            return result;
        }

        public static string InlineToHtml(string text)
        {
            return Inline(text, null, null);
        }

        private static string Inline(string text, string baseDir, Action<string> addWarning)
        {
            // 先转义 HTML，再只还原白名单 Markdown 语法
            string s = WebUtility.HtmlEncode(text ?? "");
            // 图片 ![alt](src) —— 必须在链接之前处理
            s = Regex.Replace(s, @"!\[([^\]]*)\]\(([^)\s]+)\)", delegate(Match m)
            {
                string alt = m.Groups[1].Value;
                string rawSrc = WebUtility.HtmlDecode(m.Groups[2].Value);
                if (rawSrc.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                    rawSrc.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                    rawSrc.StartsWith("data:image/", StringComparison.OrdinalIgnoreCase))
                {
                    return "<img src=\"" + WebUtility.HtmlEncode(rawSrc) + "\" alt=\"" + alt + "\" />";
                }
                string local = ResolveLocalImagePath(rawSrc, baseDir);
                if (!string.IsNullOrEmpty(local) && File.Exists(local))
                {
                    string dataUri = TryImageToDataUri(local);
                    if (!string.IsNullOrEmpty(dataUri))
                        return "<img src=\"" + dataUri + "\" alt=\"" + alt + "\" />";
                }
                if (addWarning != null) addWarning("本地图片未找到或无法读取：" + rawSrc);
                return "<span style=\"color:#B45309\">[图片未找到：" + WebUtility.HtmlEncode(rawSrc) + "]</span>";
            });

            s = Regex.Replace(s, @"`([^`]+)`", "<code>$1</code>");
            s = Regex.Replace(s, @"\*\*(.+?)\*\*|__(.+?)__", delegate(Match m) { return "<strong>" + (m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value) + "</strong>"; });
            s = Regex.Replace(s, @"(?<!\*)\*([^*]+)\*(?!\*)|(?<!_)_([^_]+)_(?!_)", delegate(Match m) { return "<em>" + (m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value) + "</em>"; });
            s = Regex.Replace(s, @"~~(.+?)~~", "<del>$1</del>");
            s = Regex.Replace(s, @"\[([^\]]+)\]\((https?://[^\s)]+)\)", "<a href=\"$2\">$1</a>");
            return s;
        }

        internal static string ResolveLocalImagePath(string rawSrc, string baseDir)
        {
            if (string.IsNullOrWhiteSpace(rawSrc)) return null;
            string cleaned = rawSrc.Trim().Trim('"');
            if (cleaned.StartsWith("file:///", StringComparison.OrdinalIgnoreCase))
                cleaned = Uri.UnescapeDataString(cleaned.Substring(8)).Replace('/', Path.DirectorySeparatorChar);
            try
            {
                if (Path.IsPathRooted(cleaned)) return Path.GetFullPath(cleaned);
                if (!string.IsNullOrEmpty(baseDir))
                    return Path.GetFullPath(Path.Combine(baseDir, cleaned.Replace('/', Path.DirectorySeparatorChar)));
            }
            catch { }
            return null;
        }

        private static string TryImageToDataUri(string filePath)
        {
            try
            {
                FileInfo fi = new FileInfo(filePath);
                if (fi.Length > 8 * 1024 * 1024) return null;
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                string mime = ext == ".jpg" || ext == ".jpeg" ? "image/jpeg"
                    : ext == ".gif" ? "image/gif"
                    : ext == ".bmp" ? "image/bmp"
                    : ext == ".webp" ? "image/webp"
                    : "image/png";
                return "data:" + mime + ";base64," + System.Convert.ToBase64String(File.ReadAllBytes(filePath));
            }
            catch { return null; }
        }

        public static string MakeAnchor(string text)
        {
            return Regex.Replace((text ?? "").ToLowerInvariant(), @"[^\w\u4e00-\u9fff -]", "").Replace(' ', '-');
        }

        internal static bool IsTableSeparatorLine(string line)
        {
            return Regex.IsMatch(line ?? "", @"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$");
        }

        internal static List<string> SplitTableCells(string line)
        {
            string s = (line ?? "").Trim();
            if (s.StartsWith("|")) s = s.Substring(1);
            if (s.EndsWith("|")) s = s.Substring(0, s.Length - 1);
            string[] cells = s.Split('|');
            List<string> result = new List<string>();
            foreach (string cell in cells) result.Add(cell.Trim());
            return result;
        }

        public static void CopyHtml(string html, string plainText)
        {
            string cf = CreateClipboardHtml(html);
            DataObject data = new DataObject();
            data.SetData(DataFormats.Html, false, cf);
            data.SetData(DataFormats.UnicodeText, true, plainText ?? "");
            Clipboard.SetDataObject(data, true);
        }

        internal static string CreateClipboardHtml(string html)
        {
            int bodyStart = html.IndexOf("<body>", StringComparison.Ordinal);
            int bodyEnd = html.LastIndexOf("</body>", StringComparison.Ordinal);
            if (bodyStart < 0 || bodyEnd < bodyStart) throw new InvalidOperationException("HTML 正文结构无效");
            string markerStart = "<!--StartFragment-->";
            string markerEnd = "<!--EndFragment-->";
            string markedHtml = html.Substring(0, bodyStart + 6) + markerStart + html.Substring(bodyStart + 6, bodyEnd - bodyStart - 6) + markerEnd + html.Substring(bodyEnd);
            string prefix = "Version:0.9\r\nStartHTML:00000000\r\nEndHTML:00000000\r\nStartFragment:00000000\r\nEndFragment:00000000\r\n";
            int startHtmlOffset = Encoding.UTF8.GetByteCount(prefix);
            int startFragment = startHtmlOffset + Encoding.UTF8.GetByteCount(html.Substring(0, bodyStart + 6) + markerStart);
            int endFragment = startFragment + Encoding.UTF8.GetByteCount(html.Substring(bodyStart + 6, bodyEnd - bodyStart - 6));
            int endHtml = startHtmlOffset + Encoding.UTF8.GetByteCount(markedHtml);
            prefix = String.Format("Version:0.9\r\nStartHTML:{0:D8}\r\nEndHTML:{1:D8}\r\nStartFragment:{2:D8}\r\nEndFragment:{3:D8}\r\n", startHtmlOffset, endHtml, startFragment, endFragment);
            return prefix + markedHtml;
        }

        private sealed class ListFrame
        {
            public int Indent;
            public bool Ordered;
        }
    }
}
