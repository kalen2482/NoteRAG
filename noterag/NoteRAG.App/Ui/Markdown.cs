using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Text;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    // ============================================================================
    // 轻量 Markdown 渲染器（v0.5.11）
    //
    // 为什么需要它：模型返回的是 markdown，早期版本把它当纯文本原样画出来，
    // 于是 "## 整体特征分析"、"|---|"、"**粗体**" 全都暴露给用户 —— 又乱又难读。
    //
    // 设计取舍：不追求 markdown 规范完备，只覆盖问答里真正会出现的语法。
    //   支持：标题(#~######)、**粗体**、`行内代码`、[文字](链接)、
    //         无序列表(- * +)、有序列表(1.)、表格(| a | b |)、代码块(```)、引用(>)、分隔线(---)
    //   不支持：图片、嵌套列表、HTML、脚注 —— 问答里几乎不出现，做了性价比低。
    //
    // 度量与绘制统一走 TextRenderer（GDI）：与气泡原有画法一致，且中文的字体回退比 GDI+ 靠谱。
    // 段落里的换行按"软换行"处理：模型自己折的行保留成硬换行，长段落再按宽度重排。
    // ============================================================================

    /// <summary>一段行内文本：普通 / 粗体 / 行内代码。</summary>
    internal class MdRun
    {
        public string Text;
        public bool Bold;
        public bool Code;

        public MdRun(string text, bool bold, bool code)
        {
            Text = text;
            Bold = bold;
            Code = code;
        }
    }

    /// <summary>一个块要用哪三种字体（普通/粗体/代码）。标题块会换成标题字号。</summary>
    internal class MdFonts
    {
        public Font Regular;
        public Font Bold;
        public Font Code;

        public MdFonts(Font regular, Font bold, Font code)
        {
            Regular = regular;
            Bold = bold;
            Code = code;
        }

        public Font Of(MdRun r)
        {
            if (r == null) return Regular;
            if (r.Code && Code != null) return Code;
            if (r.Bold && Bold != null) return Bold;
            return Regular;
        }
    }

    /// <summary>文本度量（带缓存：流式刷新时同一个字会被反复测量，不缓存会拖慢界面）。</summary>
    internal static class MdText
    {
        public const TextFormatFlags MeasFlags =
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
        public const TextFormatFlags DrawFlags =
            TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix |
            TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.SingleLine;

        private static readonly Dictionary<Font, Dictionary<string, int>> _w =
            new Dictionary<Font, Dictionary<string, int>>();
        private static readonly Dictionary<Font, int> _lh = new Dictionary<Font, int>();

        public static int W(string s, Font f)
        {
            if (string.IsNullOrEmpty(s)) return 0;
            Dictionary<string, int> m;
            if (!_w.TryGetValue(f, out m)) { m = new Dictionary<string, int>(); _w[f] = m; }
            int v;
            if (m.TryGetValue(s, out v)) return v;
            v = TextRenderer.MeasureText(s, f, new Size(int.MaxValue, int.MaxValue), MeasFlags).Width;
            if (m.Count > 4000) m.Clear();   // 简单上限，避免长时间运行无限增长
            m[s] = v;
            return v;
        }

        /// <summary>一行的高度。用"汉字+英文"混排测，比 font.Height 更贴合实际渲染。</summary>
        public static int LineH(Font f)
        {
            int v;
            if (_lh.TryGetValue(f, out v)) return v;
            v = TextRenderer.MeasureText("汉字Ag", f, new Size(int.MaxValue, int.MaxValue), MeasFlags).Height;
            _lh[f] = v;
            return v;
        }

        /// <summary>按基线对齐画一串 run，返回画完后的 x。</summary>
        public static int DrawRuns(Graphics g, int x, int y, List<MdRun> line, int lineH, MdFonts fonts, Color color)
        {
            int cx = x;
            for (int i = 0; i < line.Count; i++)
            {
                MdRun r = line[i];
                Font f = fonts.Of(r);
                int w = W(r.Text, f);
                int h = LineH(f);
                int ry = y + (lineH - h) / 2;

                if (r.Code)
                {
                    using (SolidBrush b = new SolidBrush(Theme.Surface))
                        g.FillRectangle(b, cx - Theme.S(2), y + Theme.S(1),
                            w + Theme.S(4), Math.Max(1, lineH - Theme.S(2)));
                }
                TextRenderer.DrawText(g, r.Text, f, new Point(cx, ry), color, DrawFlags);
                cx += w;
            }
            return cx;
        }

        public static int RunsWidth(List<MdRun> runs, MdFonts fonts)
        {
            int w = 0;
            for (int i = 0; i < runs.Count; i++) w += W(runs[i].Text, fonts.Of(runs[i]));
            return w;
        }

        /// <summary>不折行时"最长一行"的宽度。用于决定气泡该多宽 —— 注意要按 \n 分段算，
        /// 不能把整段加起来，否则多行短句会被当成一个超宽行、气泡被撑满。</summary>
        public static int MaxLineWidth(List<MdRun> runs, MdFonts fonts)
        {
            int max = 0, cur = 0;
            for (int i = 0; i < runs.Count; i++)
            {
                MdRun r = runs[i];
                Font f = fonts.Of(r);
                string[] parts = r.Text.Split('\n');
                for (int k = 0; k < parts.Length; k++)
                {
                    if (k > 0) { if (cur > max) max = cur; cur = 0; }
                    cur += W(parts[k], f);
                }
            }
            if (cur > max) max = cur;
            return max;
        }
    }

    /// <summary>按可用宽度把 run 序列折行。中文逐字断，英文尽量整词。</summary>
    internal static class MdWrap
    {
        private static bool IsCjk(char c) { return c >= 0x2E80; }

        private static bool IsWordChar(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') ||
                   (c >= '0' && c <= '9') || c == '_' || c == '\'';
        }

        /// <summary>切成不可再分的排版单元：中文单字、ASCII 单词、连续空格、换行、标点。</summary>
        public static List<string> Tokenize(string s)
        {
            List<string> t = new List<string>();
            int i = 0;
            while (i < s.Length)
            {
                char c = s[i];
                if (c == '\n') { t.Add("\n"); i++; }
                else if (c == ' ' || c == '\t')
                {
                    int j = i;
                    while (j < s.Length && (s[j] == ' ' || s[j] == '\t')) j++;
                    t.Add(s.Substring(i, j - i));
                    i = j;
                }
                else if (IsCjk(c)) { t.Add(s.Substring(i, 1)); i++; }
                else if (IsWordChar(c))
                {
                    int j = i;
                    while (j < s.Length && IsWordChar(s[j])) j++;
                    t.Add(s.Substring(i, j - i));
                    i = j;
                }
                else { t.Add(s.Substring(i, 1)); i++; }
            }
            return t;
        }

        private static void Append(List<MdRun> cur, string s, bool bold, bool code)
        {
            if (string.IsNullOrEmpty(s)) return;
            if (cur.Count > 0)
            {
                MdRun last = cur[cur.Count - 1];
                if (last.Bold == bold && last.Code == code) { last.Text += s; return; }
            }
            cur.Add(new MdRun(s, bold, code));
        }

        public static List<List<MdRun>> Wrap(List<MdRun> runs, int maxWidth, MdFonts fonts)
        {
            List<List<MdRun>> lines = new List<List<MdRun>>();
            List<MdRun> cur = new List<MdRun>();
            int x = 0;

            if (maxWidth < 1) maxWidth = 1;

            for (int i = 0; i < runs.Count; i++)
            {
                MdRun r = runs[i];
                Font f = fonts.Of(r);
                List<string> toks = Tokenize(r.Text);
                for (int k = 0; k < toks.Count; k++)
                {
                    string tok = toks[k];

                    if (tok == "\n")
                    {
                        lines.Add(cur);
                        cur = new List<MdRun>();
                        x = 0;
                        continue;
                    }

                    int tw = MdText.W(tok, f);
                    bool isSpace = tok[0] == ' ' || tok[0] == '\t';

                    if (x + tw > maxWidth && x > 0)
                    {
                        lines.Add(cur);
                        cur = new List<MdRun>();
                        x = 0;
                        if (isSpace) continue;          // 行首的空格丢掉
                    }

                    // 单个 token 本身就超宽（超长英文串/URL）：按字符硬切，避免整行溢出
                    if (tw > maxWidth)
                    {
                        for (int c = 0; c < tok.Length; c++)
                        {
                            string ch = tok.Substring(c, 1);
                            int cw = MdText.W(ch, f);
                            if (x + cw > maxWidth && x > 0)
                            {
                                lines.Add(cur);
                                cur = new List<MdRun>();
                                x = 0;
                            }
                            Append(cur, ch, r.Bold, r.Code);
                            x += cw;
                        }
                        continue;
                    }

                    Append(cur, tok, r.Bold, r.Code);
                    x += tw;
                }
            }
            lines.Add(cur);
            return lines;
        }
    }

    // ---------------------------------------------------------------- 块

    internal abstract class MdBlock
    {
        public int SpaceBefore;
        public int SpaceAfter;
        public int Height;

        public abstract int Measure(int width);
        public abstract void Draw(Graphics g, int x, int y, int width);
        public abstract int NaturalWidth(MdFonts fonts);
    }

    /// <summary>普通段落（也用作列表项的正文）。</summary>
    internal class MdPara : MdBlock
    {
        public List<MdRun> Runs = new List<MdRun>();
        public MdFonts Fonts = new MdFonts(Theme.FontSecondary, Theme.FontSecondaryBold, Theme.FontCode);

        private List<List<MdRun>> _lines = new List<List<MdRun>>();
        private int _lh;

        public override int Measure(int width)
        {
            _lines = MdWrap.Wrap(Runs, width, Fonts);
            _lh = MdText.LineH(Fonts.Regular);
            for (int i = 0; i < Runs.Count; i++)
            {
                int h = MdText.LineH(Fonts.Of(Runs[i]));
                if (h > _lh) _lh = h;
            }
            Height = _lines.Count * _lh;
            return Height;
        }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            int cy = y;
            for (int i = 0; i < _lines.Count; i++)
            {
                MdText.DrawRuns(g, x, cy, _lines[i], _lh, Fonts, Theme.Text);
                cy += _lh;
            }
        }

        public override int NaturalWidth(MdFonts fonts)
        {
            return MdText.MaxLineWidth(Runs, Fonts);
        }
    }

    /// <summary>标题。字号只在 H1/H2/H3 上分三档。</summary>
    internal class MdHeading : MdBlock
    {
        public int Level = 1;
        public List<MdRun> Runs = new List<MdRun>();
        public MdFonts Fonts;

        private List<List<MdRun>> _lines = new List<List<MdRun>>();
        private int _lh;

        private void EnsureFonts()
        {
            if (Fonts == null)
            {
                Font f = Level <= 1 ? Theme.FontMdH1 : (Level == 2 ? Theme.FontMdH2 : Theme.FontMdH3);
                Fonts = new MdFonts(f, f, Theme.FontCode);
            }
        }

        public override int Measure(int width)
        {
            EnsureFonts();
            _lines = MdWrap.Wrap(Runs, width, Fonts);
            _lh = MdText.LineH(Fonts.Regular);
            Height = _lines.Count * _lh;
            return Height;
        }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            int cy = y;
            for (int i = 0; i < _lines.Count; i++)
            {
                MdText.DrawRuns(g, x, cy, _lines[i], _lh, Fonts, Theme.Text);
                cy += _lh;
            }
        }

        public override int NaturalWidth(MdFonts fonts)
        {
            EnsureFonts();
            return MdText.MaxLineWidth(Runs, Fonts);
        }
    }

    /// <summary>引用块：左侧竖线 + 略淡的文字。</summary>
    internal class MdQuote : MdBlock
    {
        public List<MdRun> Runs = new List<MdRun>();
        public MdFonts Fonts = new MdFonts(Theme.FontSecondary, Theme.FontSecondaryBold, Theme.FontCode);

        private List<List<MdRun>> _lines = new List<List<MdRun>>();
        private int _lh;

        public override int Measure(int width)
        {
            _lines = MdWrap.Wrap(Runs, width - Theme.S(14), Fonts);
            _lh = MdText.LineH(Fonts.Regular);
            Height = _lines.Count * _lh;
            return Height;
        }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            using (Pen p = new Pen(Theme.Line2, Theme.Lw(2)))
                g.DrawLine(p, x + Theme.S(2), y, x + Theme.S(2), y + Height);

            int cy = y;
            for (int i = 0; i < _lines.Count; i++)
            {
                MdText.DrawRuns(g, x + Theme.S(14), cy, _lines[i], _lh, Fonts, Theme.Text2);
                cy += _lh;
            }
        }

        public override int NaturalWidth(MdFonts fonts)
        {
            return MdText.MaxLineWidth(Runs, Fonts) + Theme.S(14);
        }
    }

    /// <summary>列表：无序用圆点，有序用 "1." 这类序号，悬挂缩进对齐。</summary>
    internal class MdList : MdBlock
    {
        public List<string> Items = new List<string>();
        public bool Ordered;
        public int Start = 1;
        /// <summary>正文基准字体。由 MdParser.Parse 注入，见 MdDoc.Body 的注释。</summary>
        public MdFonts Fonts = new MdFonts(Theme.FontSecondary, Theme.FontSecondaryBold, Theme.FontCode);

        private List<List<List<MdRun>>> _itemLines = new List<List<List<MdRun>>>();
        private int _lh;
        private int _markerW;
        private int _gap;

        public override int Measure(int width)
        {
            MdFonts fonts = Fonts;
            _lh = MdText.LineH(Fonts.Regular);
            _gap = Theme.S(8);

            _markerW = MdText.W("•", Fonts.Regular);
            if (Ordered)
            {
                for (int i = 0; i < Items.Count; i++)
                {
                    int w = MdText.W((Start + i).ToString() + ".", Fonts.Regular);
                    if (w > _markerW) _markerW = w;
                }
            }

            _itemLines.Clear();
            int body = Math.Max(Theme.S(40), width - _markerW - _gap);
            int total = 0;
            for (int i = 0; i < Items.Count; i++)
            {
                List<MdRun> inline = MdParser.Inline(Items[i]);
                List<List<MdRun>> ls = MdWrap.Wrap(inline, body, fonts);
                _itemLines.Add(ls);
                total += ls.Count * _lh + Theme.S(3);
            }
            Height = total;
            return Height;
        }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            MdFonts fonts = Fonts;
            int cy = y;
            for (int i = 0; i < _itemLines.Count; i++)
            {
                string marker = Ordered ? ((Start + i).ToString() + ".") : "•";
                TextRenderer.DrawText(g, marker, Fonts.Regular,
                    new Point(x, cy), Ordered ? Theme.Text2 : Theme.Primary, MdText.DrawFlags);

                List<List<MdRun>> ls = _itemLines[i];
                for (int k = 0; k < ls.Count; k++)
                {
                    MdText.DrawRuns(g, x + _markerW + _gap, cy, ls[k], _lh, fonts, Theme.Text);
                    cy += _lh;
                }
                cy += Theme.S(3);
            }
        }

        public override int NaturalWidth(MdFonts fonts)
        {
            int w = 0;
            for (int i = 0; i < Items.Count; i++)
            {
                int iw = MdText.W(Items[i], Fonts.Regular);
                if (iw > w) w = iw;
            }
            return w + _markerW + _gap;
        }
    }

    /// <summary>表格：按内容分配列宽，超出总宽则等比压缩并让单元格内折行。</summary>
    internal class MdTable : MdBlock
    {
        public List<string> Head = new List<string>();
        public List<List<string>> Rows = new List<List<string>>();
        public MdFonts Fonts = new MdFonts(Theme.FontSecondary, Theme.FontSecondaryBold, Theme.FontCode);

        private int[] _colW;
        private List<List<List<MdRun>>> _headLines = new List<List<List<MdRun>>>();
        private List<List<List<List<MdRun>>>> _rowLines = new List<List<List<List<MdRun>>>>();
        private int[] _rowH;
        private int _headH;
        private int _padX;
        private int _padY;
        private int _lh;
        private int _cols;

        private static string Cell(List<string> row, int c)
        {
            return c < row.Count ? row[c] : "";
        }

        public override int Measure(int width)
        {
            _lh = MdText.LineH(Fonts.Regular);
            _padX = Theme.S(8);
            _padY = Theme.S(5);
            _cols = Head.Count;
            _colW = new int[_cols];
            if (_cols == 0) { Height = 0; return 0; }

            // 先按"不折行"的自然宽度分配，总和超了就等比压缩
            int[] natural = new int[_cols];
            for (int c = 0; c < _cols; c++)
            {
                int w = MdText.W(Head[c], Fonts.Bold);
                for (int r = 0; r < Rows.Count; r++)
                {
                    int cw = MdText.W(Cell(Rows[r], c), Fonts.Regular);
                    if (cw > w) w = cw;
                }
                natural[c] = w + _padX * 2;
            }

            int total = 0;
            for (int c = 0; c < _cols; c++) total += natural[c];

            if (total <= width)
            {
                for (int c = 0; c < _cols; c++) _colW[c] = natural[c];
            }
            else
            {
                int min = Theme.S(46);
                int acc = 0;
                for (int c = 0; c < _cols; c++)
                {
                    _colW[c] = Math.Max(min, (int)((long)natural[c] * width / total));
                    acc += _colW[c];
                }
                // 压缩后仍超出，就把最宽的列再削一点（保证不越界）
                while (acc > width)
                {
                    int big = 0;
                    for (int c = 1; c < _cols; c++) if (_colW[c] > _colW[big]) big = c;
                    if (_colW[big] <= min) break;
                    _colW[big] -= Theme.S(4);
                    acc -= Theme.S(4);
                }
            }

            // 表头
            _headLines.Clear();
            int headMax = 1;
            for (int c = 0; c < _cols; c++)
            {
                List<MdRun> one = new List<MdRun>();
                one.Add(new MdRun(Head[c], true, false));
                List<List<MdRun>> ls = MdWrap.Wrap(one, Math.Max(Theme.S(10), _colW[c] - _padX * 2), Fonts);
                _headLines.Add(ls);
                if (ls.Count > headMax) headMax = ls.Count;
            }
            _headH = headMax * _lh + _padY * 2;

            // 每行
            _rowLines.Clear();
            _rowH = new int[Rows.Count];
            for (int r = 0; r < Rows.Count; r++)
            {
                List<List<List<MdRun>>> rowCells = new List<List<List<MdRun>>>();
                int maxLines = 1;
                for (int c = 0; c < _cols; c++)
                {
                    List<MdRun> inline = MdParser.Inline(Cell(Rows[r], c));
                    List<List<MdRun>> ls = MdWrap.Wrap(inline, Math.Max(Theme.S(10), _colW[c] - _padX * 2), Fonts);
                    rowCells.Add(ls);
                    if (ls.Count > maxLines) maxLines = ls.Count;
                }
                _rowLines.Add(rowCells);
                _rowH[r] = maxLines * _lh + _padY * 2;
            }

            int h = _headH;
            for (int r = 0; r < _rowH.Length; r++) h += _rowH[r];
            Height = h;
            return Height;
        }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            if (_cols == 0) return;
            int tableW = 0;
            for (int c = 0; c < _cols; c++) tableW += _colW[c];

            // 表头底色
            using (SolidBrush b = new SolidBrush(Theme.Surface))
                g.FillRectangle(b, x, y, tableW, _headH);

            using (Pen pen = new Pen(Theme.Line, Theme.LineW))
            {
                // 横线
                int cy = y;
                g.DrawLine(pen, x, cy, x + tableW, cy);
                cy += _headH;
                g.DrawLine(pen, x, cy, x + tableW, cy);
                for (int r = 0; r < _rowH.Length; r++)
                {
                    cy += _rowH[r];
                    g.DrawLine(pen, x, cy, x + tableW, cy);
                }
                // 竖线
                int cx = x;
                g.DrawLine(pen, cx, y, cx, cy);
                for (int c = 0; c < _cols; c++)
                {
                    cx += _colW[c];
                    g.DrawLine(pen, cx, y, cx, cy);
                }
            }

            // 表头文字
            int tx = x;
            for (int c = 0; c < _cols; c++)
            {
                int ty = y + _padY;
                List<List<MdRun>> ls = _headLines[c];
                for (int k = 0; k < ls.Count; k++)
                {
                    MdText.DrawRuns(g, tx + _padX, ty, ls[k], _lh, Fonts, Theme.Text);
                    ty += _lh;
                }
                tx += _colW[c];
            }

            // 数据行
            int ry = y + _headH;
            for (int r = 0; r < Rows.Count; r++)
            {
                int tx2 = x;
                for (int c = 0; c < _cols; c++)
                {
                    int ty = ry + _padY;
                    List<List<MdRun>> ls = _rowLines[r][c];
                    for (int k = 0; k < ls.Count; k++)
                    {
                        MdText.DrawRuns(g, tx2 + _padX, ty, ls[k], _lh, Fonts, Theme.Text);
                        ty += _lh;
                    }
                    tx2 += _colW[c];
                }
                ry += _rowH[r];
            }
        }

        public override int NaturalWidth(MdFonts fonts)
        {
            int total = 0;
            for (int c = 0; c < _cols; c++) total += _colW == null ? 0 : _colW[c];
            return total;
        }
    }

    /// <summary>代码块：白底 + 边框，等宽字体，过长内容横向裁掉（不换行，保持代码形态）。</summary>
    internal class MdCode : MdBlock
    {
        public List<string> Lines = new List<string>();

        private int _lh;
        private int _pad;

        public override int Measure(int width)
        {
            _lh = MdText.LineH(Theme.FontCode);
            _pad = Theme.S(9);
            Height = Lines.Count * _lh + _pad * 2;
            if (Height < _pad * 2 + _lh) Height = _pad * 2 + _lh;
            return Height;
        }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            Rectangle r = new Rectangle(x, y, Math.Max(1, width - 1), Math.Max(1, Height - 1));
            using (GraphicsPath p = Shape.Rounded(r, Theme.S(6)))
            {
                using (SolidBrush b = new SolidBrush(Theme.Surface)) g.FillPath(b, p);
                using (Pen pen = new Pen(Theme.Line, Theme.LineW)) g.DrawPath(pen, p);
            }

            Region old = g.Clip;
            g.SetClip(r, CombineMode.Intersect);
            int cy = y + _pad;
            for (int i = 0; i < Lines.Count; i++)
            {
                TextRenderer.DrawText(g, Lines[i], Theme.FontCode, new Point(x + _pad, cy),
                    Theme.Text2, MdText.DrawFlags);
                cy += _lh;
            }
            g.Clip = old;
        }

        public override int NaturalWidth(MdFonts fonts)
        {
            int w = 0;
            for (int i = 0; i < Lines.Count; i++)
            {
                int lw = MdText.W(Lines[i], Theme.FontCode);
                if (lw > w) w = lw;
            }
            return w + _pad * 2;
        }
    }

    /// <summary>分隔线。</summary>
    internal class MdRule : MdBlock
    {
        public override int Measure(int width) { Height = Theme.S(1); return Height; }

        public override void Draw(Graphics g, int x, int y, int width)
        {
            using (Pen p = new Pen(Theme.Line2, Theme.LineW))
                g.DrawLine(p, x, y + Height / 2, x + width, y + Height / 2);
        }

        public override int NaturalWidth(MdFonts fonts) { return 0; }
    }

    // ---------------------------------------------------------------- 文档

    internal class MdDoc
    {
        public List<MdBlock> Blocks = new List<MdBlock>();
        public int Height;

        /// <summary>
        /// 这份文档的正文基准字体（各块共用同一个实例，保证"量"和"画"口径一致）。
        ///
        /// 为什么需要它：同一个引擎要服务两类界面 —— 知识库预览偏小（次要字号 10.5pt），
        /// 聊天回答是主阅读面（正文 11.5pt）。字体写死在每个块里，就会出现
        /// "参数传了但没人用"，最后仍然按 10.5pt 画。
        /// </summary>
        public MdFonts Body;

        public void Measure(int width)
        {
            if (width < 1) width = 1;
            int y = 0;
            for (int i = 0; i < Blocks.Count; i++)
            {
                MdBlock b = Blocks[i];
                y += b.SpaceBefore;
                y += b.Measure(width);
                y += b.SpaceAfter;
            }
            Height = y;
        }

        public void Draw(Graphics g, int x, int y, int width)
        {
            int cy = y;
            for (int i = 0; i < Blocks.Count; i++)
            {
                MdBlock b = Blocks[i];
                cy += b.SpaceBefore;
                b.Draw(g, x, cy, width);
                cy += b.Height;
                cy += b.SpaceAfter;
            }
        }

        /// <summary>内容"想要"多宽（不折行的自然宽度）。气泡据此决定自己的宽度。</summary>
        public int NaturalWidth(int maxWidth)
        {
            // ★ 先按 maxWidth 整体测一遍再取自然宽度 ★
            // 各块的内部状态（表格列宽、标题字体、列表符号宽）都是在 Measure 里算出来的。
            // 气泡是"先问宽、再定宽"（PreferredWidth → LayoutBubble），若这里不先跑一次，
            // 标题块会因为 Fonts 还是 null 而直接空引用崩溃。
            // 这次测量随后会被 LayoutBubble 用真实宽度覆盖，不影响最终排版。
            Measure(maxWidth);

            MdFonts f = Body != null ? Body
                : new MdFonts(Theme.FontSecondary, Theme.FontSecondaryBold, Theme.FontCode);
            int w = 0;
            for (int i = 0; i < Blocks.Count; i++)
            {
                int bw = Blocks[i].NaturalWidth(f);
                if (bw > w) w = bw;
            }
            if (w > maxWidth) w = maxWidth;
            return w;
        }
    }

    // ---------------------------------------------------------------- 解析

    internal static class MdParser
    {
        private static void Flush(List<MdRun> runs, StringBuilder buf, bool bold, bool code)
        {
            if (buf.Length == 0) return;
            runs.Add(new MdRun(buf.ToString(), bold, code));
            buf.Length = 0;
        }

        /// <summary>行内解析：**粗体**、__粗体__、`代码`、[文字](链接)。</summary>
        public static List<MdRun> Inline(string s)
        {
            List<MdRun> runs = new List<MdRun>();
            if (string.IsNullOrEmpty(s)) return runs;

            StringBuilder buf = new StringBuilder();
            int i = 0;
            while (i < s.Length)
            {
                char c = s[i];

                if (c == '*' && i + 1 < s.Length && s[i + 1] == '*')
                {
                    int end = s.IndexOf("**", i + 2, StringComparison.Ordinal);
                    if (end > i + 2)
                    {
                        Flush(runs, buf, false, false);
                        runs.Add(new MdRun(s.Substring(i + 2, end - i - 2), true, false));
                        i = end + 2;
                        continue;
                    }
                }

                if (c == '_' && i + 1 < s.Length && s[i + 1] == '_')
                {
                    int end = s.IndexOf("__", i + 2, StringComparison.Ordinal);
                    if (end > i + 2)
                    {
                        Flush(runs, buf, false, false);
                        runs.Add(new MdRun(s.Substring(i + 2, end - i - 2), true, false));
                        i = end + 2;
                        continue;
                    }
                }

                if (c == '`')
                {
                    int end = s.IndexOf('`', i + 1);
                    if (end > i + 1)
                    {
                        Flush(runs, buf, false, false);
                        runs.Add(new MdRun(s.Substring(i + 1, end - i - 1), false, true));
                        i = end + 1;
                        continue;
                    }
                }

                if (c == '[')
                {
                    int rb = s.IndexOf(']', i + 1);
                    if (rb > i && rb + 1 < s.Length && s[rb + 1] == '(')
                    {
                        int rp = s.IndexOf(')', rb + 2);
                        if (rp > rb)
                        {
                            string txt = s.Substring(i + 1, rb - i - 1);
                            string url = s.Substring(rb + 2, rp - rb - 2);
                            buf.Append(txt);
                            if (url.Length > 0 && url != txt)
                                buf.Append("（").Append(url).Append("）");
                            i = rp + 1;
                            continue;
                        }
                    }
                }

                buf.Append(c);
                i++;
            }
            Flush(runs, buf, false, false);
            return runs;
        }

        private static bool IsRule(string t)
        {
            if (t.Length < 3) return false;
            char k = t[0];
            if (k != '-' && k != '*' && k != '_') return false;
            for (int i = 0; i < t.Length; i++)
            {
                if (t[i] == ' ') continue;
                if (t[i] != k) return false;
            }
            return true;
        }

        private static int HeadingLevel(string t)
        {
            int n = 0;
            while (n < t.Length && t[n] == '#') n++;
            if (n == 0 || n > 6) return 0;
            if (n < t.Length && t[n] != ' ') return 0;   // "#标签" 不是标题
            return n;
        }

        private static bool IsTableSep(string line)
        {
            string t = line.Trim();
            if (t.Length < 3 || t.IndexOf('-') < 0) return false;
            for (int i = 0; i < t.Length; i++)
            {
                char c = t[i];
                if (c != '-' && c != '|' && c != ':' && c != ' ') return false;
            }
            return true;
        }

        private static List<string> SplitRow(string line)
        {
            string t = line.Trim();
            if (t.StartsWith("|")) t = t.Substring(1);
            if (t.EndsWith("|")) t = t.Substring(0, t.Length - 1);
            string[] parts = t.Split('|');
            List<string> r = new List<string>();
            for (int i = 0; i < parts.Length; i++) r.Add(parts[i].Trim());
            return r;
        }

        private static bool IsBullet(string t)
        {
            return t.Length >= 2 && (t[0] == '-' || t[0] == '*' || t[0] == '+') && t[1] == ' ';
        }

        private static bool IsOrdered(string t, out int num)
        {
            num = 0;
            int i = 0;
            while (i < t.Length && t[i] >= '0' && t[i] <= '9') i++;
            if (i == 0 || i >= t.Length) return false;
            if (t[i] != '.' && t[i] != ')') return false;
            if (i + 1 >= t.Length || t[i + 1] != ' ') return false;
            num = int.Parse(t.Substring(0, i));
            return true;
        }

        private static bool IsBlockStart(string t, string[] raw, int i)
        {
            if (t.StartsWith("```")) return true;
            if (IsRule(t)) return true;
            if (HeadingLevel(t) > 0) return true;
            if (t.StartsWith(">")) return true;
            if (IsBullet(t)) return true;
            int dummy;
            if (IsOrdered(t, out dummy)) return true;
            if (t.IndexOf('|') >= 0 && i + 1 < raw.Length && IsTableSep(raw[i + 1])) return true;
            return false;
        }

        public static MdDoc Parse(string src)
        {
            return Parse(src, null);
        }

        /// <summary>
        /// 解析 markdown。<paramref name="body"/> 为正文基准字体，null 表示用次要字号（10.5pt）。
        /// 所有正文类块都拿到同一个 MdFonts 实例 —— 量宽、折行、绘制因此不可能对不上。
        /// </summary>
        public static MdDoc Parse(string src, MdFonts body)
        {
            MdFonts f = body != null ? body
                : new MdFonts(Theme.FontSecondary, Theme.FontSecondaryBold, Theme.FontCode);
            MdDoc doc = new MdDoc();
            doc.Body = f;
            if (string.IsNullOrEmpty(src)) return doc;

            string[] raw = src.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            int i = 0;
            while (i < raw.Length)
            {
                string t = raw[i].Trim();
                if (t.Length == 0) { i++; continue; }

                // 代码块
                if (t.StartsWith("```"))
                {
                    MdCode c = new MdCode();
                    i++;
                    while (i < raw.Length && !raw[i].Trim().StartsWith("```"))
                    {
                        c.Lines.Add(raw[i]);
                        i++;
                    }
                    if (i < raw.Length) i++;    // 跳过收尾的 ```
                    if (c.Lines.Count == 0) c.Lines.Add("");
                    c.SpaceBefore = Theme.S(6);
                    c.SpaceAfter = Theme.S(8);
                    doc.Blocks.Add(c);
                    continue;
                }

                // 分隔线
                if (IsRule(t))
                {
                    MdRule r = new MdRule();
                    r.SpaceBefore = Theme.S(10);
                    r.SpaceAfter = Theme.S(10);
                    doc.Blocks.Add(r);
                    i++;
                    continue;
                }

                // 标题
                int lvl = HeadingLevel(t);
                if (lvl > 0)
                {
                    MdHeading h = new MdHeading();
                    h.Level = lvl;
                    h.Runs = Inline(t.Substring(lvl).Trim());
                    h.SpaceBefore = doc.Blocks.Count == 0 ? 0 : Theme.S(12);
                    h.SpaceAfter = Theme.S(6);
                    doc.Blocks.Add(h);
                    i++;
                    continue;
                }

                // 表格
                if (t.IndexOf('|') >= 0 && i + 1 < raw.Length && IsTableSep(raw[i + 1]))
                {
                    MdTable tb = new MdTable();
                    tb.Fonts = f;
                    tb.Head = SplitRow(t);
                    i += 2;
                    while (i < raw.Length)
                    {
                        string rt = raw[i].Trim();
                        if (rt.Length == 0 || rt.IndexOf('|') < 0) break;
                        tb.Rows.Add(SplitRow(rt));
                        i++;
                    }
                    tb.SpaceBefore = Theme.S(7);
                    tb.SpaceAfter = Theme.S(9);
                    doc.Blocks.Add(tb);
                    continue;
                }

                // 引用
                if (t.StartsWith(">"))
                {
                    List<string> parts = new List<string>();
                    while (i < raw.Length && raw[i].Trim().StartsWith(">"))
                    {
                        string s2 = raw[i].Trim();
                        parts.Add(s2.Length > 1 ? s2.Substring(1).Trim() : "");
                        i++;
                    }
                    MdQuote q = new MdQuote();
                    q.Fonts = f;
                    q.Runs = Inline(string.Join("\n", parts.ToArray()));
                    q.SpaceBefore = Theme.S(7);
                    q.SpaceAfter = Theme.S(7);
                    doc.Blocks.Add(q);
                    continue;
                }

                // 列表
                bool bullet = IsBullet(t);
                int first = 0;
                bool ordered = !bullet && IsOrdered(t, out first);
                if (bullet || ordered)
                {
                    MdList ls = new MdList();
                    ls.Fonts = f;
                    ls.Ordered = ordered;
                    ls.Start = ordered ? first : 1;
                    while (i < raw.Length)
                    {
                        string s2 = raw[i].Trim();
                        if (s2.Length == 0) break;

                        if (ordered)
                        {
                            int n2;
                            if (!IsOrdered(s2, out n2)) break;
                            int sp = s2.IndexOf(' ');
                            ls.Items.Add(sp > 0 ? s2.Substring(sp + 1).Trim() : s2);
                        }
                        else
                        {
                            if (!IsBullet(s2)) break;
                            ls.Items.Add(s2.Substring(2).Trim());
                        }
                        i++;
                    }
                    ls.SpaceBefore = Theme.S(6);
                    ls.SpaceAfter = Theme.S(7);
                    doc.Blocks.Add(ls);
                    continue;
                }

                // 段落：连续的普通行（模型自己折的行原样保留）
                {
                    List<string> parts = new List<string>();
                    while (i < raw.Length)
                    {
                        string s2 = raw[i];
                        string tt = s2.Trim();
                        if (tt.Length == 0) break;
                        if (parts.Count > 0 && IsBlockStart(tt, raw, i)) break;
                        parts.Add(tt);
                        i++;
                    }
                    if (parts.Count == 0) { i++; continue; }
                    MdPara p = new MdPara();
                    p.Fonts = f;
                    p.Runs = Inline(string.Join("\n", parts.ToArray()));
                    p.SpaceBefore = doc.Blocks.Count == 0 ? 0 : Theme.S(6);
                    p.SpaceAfter = Theme.S(6);
                    doc.Blocks.Add(p);
                }
            }
            return doc;
        }
    }
}
