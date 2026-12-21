using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>来源 chip / 查看原文 chip：胶囊，可点击，hover 微亮。</summary>
    public class SourceChip : Control
    {
        /// <summary>
        /// ★ 0.5.36：测量与绘制必须用同一套 flags。
        ///
        /// 旧实现测量走 MeasureText 默认参数（左右各带几像素内边距），绘制走
        /// HorizontalCenter + 固定宽度，两者口径不同 —— 宽度算下来刚好差一点点，
        /// 于是居中绘制时首尾各被裁掉半个字：《其他（于 2026-9-2）》在界面上显示成
        /// « 其他（于 2026-9-2）》。用户看到的是"引号错位"，本质是宽度少给了。
        ///
        /// NoPadding 让测量只算字形本身的宽度，再显式加左右各 12px 的内边距，
        /// 这样无论字体、DPI、文字内容怎么变都不会再挤到边缘。
        /// </summary>
        private const TextFormatFlags ChipFlags =
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;

        private string _label = "";
        public bool Link;          // false=绿色来源 chip；true=紫色查看原文 chip
        public SourceInfo Info;

        /// <summary>
        /// 胶囊背后那一层要填什么颜色。
        ///
        /// ★ 0.5.36：这一项是必须的，不能靠 Parent.BackColor 猜。
        /// ChatBubble 的 BackColor 是 **透明**（它自己画气泡形状，靠 SupportsTransparentBackColor），
        /// 而 g.Clear(透明色) 在 GDI+ 里等于填**黑色** —— 于是每个胶囊的圆角外侧都留下四个黑角。
        /// 0.5.35 之前胶囊只有 20px 高、字又小，黑角不明显；这一版胶囊变大后一眼就能看见。
        /// 由 ChatBubble 在创建胶囊时告知实际底色（用户气泡紫底 / AI 气泡灰底）。
        /// </summary>
        public Color BackFill = Theme.Bg;

        private bool _hover;

        public string Label
        {
            get { return _label; }
            set { _label = value == null ? "" : value; UpdateSize(); Invalidate(); }
        }

        public SourceChip()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            // 9.5pt（FontSmall）：胶囊是辅助信息，不该比正文抢眼，但也不能小到看不清。
            Font = Theme.FontSmall;
            Cursor = Cursors.Hand;
            Height = Theme.S(26);
            UpdateSize();
        }

        public int MeasureWidth()
        {
            Size s = TextRenderer.MeasureText(_label, Font, new Size(int.MaxValue, int.MaxValue), ChipFlags);
            // 左右各 12px：既要容纳《》这类全角标点的字形留白，也让胶囊看起来不憋。
            return s.Width + Theme.S(24);
        }

        public void UpdateSize()
        {
            int w = MeasureWidth();
            if (w < Theme.S(40)) w = Theme.S(40);   // 极短标签也给一个能点的最小宽度
            Width = w;
        }

        protected override void OnTextChanged(EventArgs e) { UpdateSize(); Invalidate(); base.OnTextChanged(e); }
        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackFill);

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            Color bg = Link ? Theme.PrimarySoft : Theme.OkSoft;
            Color bd = Link ? Theme.ChipLine : Theme.OkLine;
            Color fg = Link ? Theme.Primary : Theme.Ok;
            if (_hover) bg = Shape.Blend(bg, Theme.Surface, 0.45);

            using (GraphicsPath p = Shape.Pill(r))
            {
                using (SolidBrush b = new SolidBrush(bg)) g.FillPath(b, p);
                using (Pen pen = new Pen(bd, Theme.LineW)) g.DrawPath(pen, p);
            }
            TextRenderer.DrawText(g, _label, Font, new Rectangle(0, 0, Width, Height), fg,
                ChipFlags | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }
    }

    /// <summary>
    /// 聊天气泡：用户右对齐紫底（文字 #4A0F6B），AI 左对齐灰底；AI 气泡底部含来源 chip 区（虚线分隔 + 「来源」标签）。
    /// </summary>
    public class ChatBubble : Control
    {
        public bool IsUser;

        /// <summary>
        /// 是否按 markdown 渲染正文（v0.5.11）。
        /// AI 回答打开；用户自己提的问题不开 —— 用户输入的字面内容不该被当成格式解析。
        /// </summary>
        public bool Markdown;

        private string _text = "";
        private MdDoc _doc;             // 解析结果（非 null 时正文走 markdown 渲染）
        private bool _thinking;
        private List<SourceInfo> _sources = new List<SourceInfo>();
        private List<SourceChip> _chips = new List<SourceChip>();
        private SourceChip _linkChip;
        // ★ 0.5.36：动作行（"复制"）改成自绘，不再用原生 Button。
        // 原生 Button 在这个"透明父容器 + 自绘圆角"的气泡里渲染不可靠：
        // 实测它只画出左边半个字、下半截还被气泡圆角裁掉（Width/Bounds 都是对的，是
        // 原生控件与透明父窗口的组合问题）。而 SourceChip 走的是同一套 TextRenderer 自绘，
        // 从来没出过这种事 —— 所以统一改自绘，顺便和「查看原文」看起来是一家人。
        //
        // ★ 0.5.37：正文也不再塞 RichTextBox，改由 MdDoc 自绘（见 onPaint / LayoutBubble）。
        // RichTextBox 是原生控件，字号口径和自绘文字不同；而气泡高度是"我们自己算"的、
        // 文字却是"它自己排"的，两套换行算法永远在打架 —— 先后表现为底部大片空白、
        // 正文末尾被来源分割线裁掉半行、以及正文比左侧导航大一圈。
        // 现在量宽、折行、绘制全部来自同一个 MdDoc 实例，这类错位在结构上就不存在了。
        private readonly MdFonts _bodyFonts;
        private bool _errorText;
        private Timer _anim;
        private int _phase;

        private Rectangle _textRect;
        private int _sepY;
        private int _lblY;
        private int _chipTop;
        private int _chipRows;
        private bool _hasSources;
        private int _actionTop;
        private Rectangle _actionRect;
        private bool _actionHover;

        private string _thinkingText = "正在思考…";
        private static int PadX { get { return Theme.S(12); } }
        private static int PadY { get { return Theme.S(9); } }
        private static int Radius { get { return Theme.S(10); } }
        private static int Tail { get { return Theme.S(3); } }
        private static int ChipH { get { return Theme.S(23); } }
        private static int ChipRowH { get { return Theme.S(28); } }
        private static int ActionH { get { return Theme.S(22); } }

        public event Action<SourceInfo> SourceClicked;
        public event Action OriginalClicked;
        public event Action MessageCopied;
        public event Action<string> ActionFailed;

        public ChatBubble()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            // ★ 0.5.37：正文用 Theme.FontBody（磅值、走 GDI+），和左侧导航、卡片标题
            // 用的是同一套字号与同一套换算规则 —— 这是"字体大小统一"的前提。
            Font = Theme.FontBody;
            _bodyFonts = new MdFonts(Theme.FontBody, Theme.FontBodyBold, Theme.FontCode);
            // ★ 0.5.39：底色调成不透明的面板色，去掉 SupportsTransparentBackColor。
            // 旧实现用透明背景，在双缓冲滚动区上、流式回答每秒重绘几十次时会留下鬼影
            // （气泡移位/缩放后旧像素没被擦干净），表现为"来源胶囊与复制互相叠压"等残影。
            // 圆角外侧本来就在 OnPaint 里 g.Clear(Parent.BackColor) 清成面板色，所以改成
            // 不透明底后视觉完全一致，但重绘时先以不透明色擦底，鬼影消失。
            BackColor = Theme.Surface;

            _anim = new Timer();
            _anim.Interval = 300;
            _anim.Tick += delegate { _phase = (_phase + 1) % 3; Invalidate(); };
        }

        /// <summary>"复制"动作的宽度：按文字实测，左右各留 14px 内边距。</summary>
        private static int ActionWidth()
        {
            Size s = TextRenderer.MeasureText("复制", Theme.FontSmall, new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            return s.Width + Theme.S(28);
        }

        private void CopyMessage()
        {
            if (string.IsNullOrEmpty(_text)) return;
            try
            {
                Clipboard.SetText(_text);
                if (MessageCopied != null) MessageCopied();
            }
            catch (Exception ex)
            {
                if (ActionFailed != null) ActionFailed("复制失败：" + ex.Message);
            }
        }

        public string MessageText { get { return _text; } }
        public List<SourceInfo> Sources { get { return _sources; } }

        public void SetText(string t)
        {
            // ★ 0.5.35：模型会在正文里插 "<kb doc="xxx.md" chunk_id="…" />" 这类引用标签
            // （提示词教它标出处，它顺手造了个 XML）。这是纯文本控件，标签会被原样显示出来，
            // 用户看到的就是一堆尖括号。来源本来就在气泡下方单独列出，这里直接抹掉。
            _text = Markdown ? StripCitationTags(t == null ? "" : t) : (t == null ? "" : t);
            _errorText = false;
            _doc = Markdown ? MdParser.Parse(_text, _bodyFonts) : null;
            Invalidate();
        }

        private static readonly Regex CitationTag = new Regex(
            @"<\s*kb\b[^>]*?/?>|<\s*/\s*kb\s*>|<\s*/?\s*(?:doc|chunk)\b[^>]*?/?>",
            RegexOptions.IgnoreCase | RegexOptions.Singleline);

        /// <summary>去掉模型自造的引用标签，并把因此产生的多余空格收拾干净。</summary>
        private static string StripCitationTags(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf('<') < 0) return text;
            string cleaned = CitationTag.Replace(text, "");
            cleaned = Regex.Replace(cleaned, @"[ \t]+\n", "\n");
            cleaned = Regex.Replace(cleaned, @"[ \t]{2,}", " ");
            return cleaned;
        }

        // 出错答案：以红字渲染（与正常答案区分）
        public void SetTextError(string t)
        {
            _text = t == null ? "" : t;
            _errorText = true;
            _doc = null;              // 出错信息是纯文本，不按 markdown 解析
            Invalidate();
        }

        // 旧调用兼容入口；空来源不会创建或绘制来源区。
        public void SetNoSourceNotice()
        {
            SetSources(null);
        }

        public void SetThinking(bool b)
        {
            _thinking = b;
            if (b) _anim.Start(); else _anim.Stop();
            Invalidate();
        }

        public void SetThinkingText(string text)
        {
            _thinkingText = string.IsNullOrEmpty(text) ? "正在思考…" : text;
            Invalidate();
        }

        public void SetSources(List<SourceInfo> sources)
        {
            for (int i = 0; i < _chips.Count; i++) { Controls.Remove(_chips[i]); _chips[i].Dispose(); }
            _chips.Clear();
            if (_linkChip != null) { Controls.Remove(_linkChip); _linkChip.Dispose(); _linkChip = null; }

            _sources = sources == null ? new List<SourceInfo>() : sources;

            // ★ 0.5.36：标签统一成"页面名"并去重。
            // 旧实现直接把 PageHint 拼进《》，而 PageHint 有时取自引擎的 title、有时取自文件名，
            // 于是同一批标签里有的带 .md 有的不带；同一篇笔记被引用两次就出现两个一样的胶囊，
            // 8 个胶囊挤成一片，把「查看原文」压到边缘。
            List<string> seen = new List<string>();
            for (int i = 0; i < _sources.Count; i++)
            {
                SourceInfo si = _sources[i];
                if (si == null) continue;
                string hint = CleanHint(si.PageHint);
                if (hint.Length == 0) hint = "未知页面";
                if (seen.Contains(hint)) continue;      // 同一篇笔记只出现一次
                seen.Add(hint);

                SourceChip c = new SourceChip();
                c.Label = "《" + hint + "》";
                c.Link = false;
                c.Info = si;
                c.Click += delegate(object s, EventArgs e) { if (SourceClicked != null) SourceClicked(c.Info); };
                Controls.Add(c);
                _chips.Add(c);
            }
            if (_chips.Count > 0)
            {
                _linkChip = new SourceChip();
                _linkChip.Label = "查看原文";
                _linkChip.Link = true;
                _linkChip.Info = _chips[0].Info;
                _linkChip.Click += delegate(object s, EventArgs e) { if (OriginalClicked != null) OriginalClicked(); };
                Controls.Add(_linkChip);
            }
            _hasSources = _chips.Count > 0 || _linkChip != null;
            Invalidate();
        }

        /// <summary>把来源提示清理成"页面名"：去掉 .md/.markdown 后缀与首尾空白，压缩内部空白。</summary>
        private static string CleanHint(string raw)
        {
            string t = (raw ?? "").Trim();
            if (t.Length == 0) return "";
            if (t.EndsWith(".markdown", StringComparison.OrdinalIgnoreCase)) t = t.Substring(0, t.Length - 9);
            else if (t.EndsWith(".md", StringComparison.OrdinalIgnoreCase)) t = t.Substring(0, t.Length - 3);
            t = Regex.Replace(t, "\\s+", " ");
            return t.Trim();
        }

        // 依据文本与来源 chip 计算期望宽度
        public int PreferredWidth(int maxWidth)
        {
            int pad = PadX * 2;

            // 来源 chip 那一行也可能比正文宽，取两者较大值。
            // ★ 0.5.36：但这行**不能无限撑宽气泡** —— 旧实现把十几个胶囊的宽度全部累加，
            // 结果短答案也被拉成整行宽，胶囊挤成一排还压住了「查看原文」。
            // 给一个上限，超出就交给 LayoutBubble 换行（换行逻辑本来就有）。
            int rowW = pad;
            for (int i = 0; i < _chips.Count; i++) rowW += _chips[i].Width + Theme.S(8);
            if (_linkChip != null) rowW += _linkChip.Width + Theme.S(4);
            int rowCap = Math.Max(Theme.S(260), (int)(maxWidth * 0.72));
            if (rowW > rowCap) rowW = rowCap;

            if (_thinking && _text.Length == 0)
            {
                Size st = TextRenderer.MeasureText(_thinkingText, Theme.FontSmall,
                    new Size(maxWidth, int.MaxValue), TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                int tw = pad + Theme.S(38) + st.Width + Theme.S(8);
                return Math.Min(maxWidth, Math.Max(Theme.S(120), tw));
            }

            int w;
            if (_doc != null)
            {
                // markdown 正文：按"最长一行不折行"的自然宽度要空间
                int cap = Math.Max(Theme.S(60), maxWidth - pad);
                w = _doc.NaturalWidth(cap) + pad;
                if (w < rowW) w = rowW;
            }
            else
            {
                int textCap = Math.Max(Theme.S(60), maxWidth - pad);
                Size ts = TextRenderer.MeasureText(_text.Length == 0 ? " " : _text, Font,
                    new Size(textCap, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
                w = ts.Width + pad;
                if (_text.Length < 30 && w < rowW) w = rowW;
            }

            if (w > maxWidth) w = maxWidth;
            int minActionWidth = PadX * 2 + Theme.S(52);
            if (w < minActionWidth) w = minActionWidth;
            return w;
        }

        // 设置最终宽度并计算高度、摆放 chip
        public void LayoutBubble(int width)
        {
            int minActionWidth = PadX * 2 + Theme.S(52);
            if (width < minActionWidth) width = minActionWidth;
            Width = width;

            int textW = width - PadX * 2;
            int bodyH;
            if (_thinking && _text.Length == 0)
            {
                bodyH = Theme.S(20);
                _textRect = new Rectangle(PadX, PadY, textW, bodyH);
                Height = PadY * 2 + bodyH;
                _actionRect = Rectangle.Empty;
                Invalidate();
                return;
            }
            else if (_doc != null)
            {
                // ★ 0.5.37：高度直接问 markdown 引擎 —— 而真正画字的也是它。
                // 量多少、画多少，不存在"估算值和实际排版不一致"的缝隙，
                // 也就不会再有底部空白或末尾被裁掉半行。
                _doc.Measure(textW);
                bodyH = Math.Max(_doc.Height, Theme.S(16)) + Theme.S(2);
            }
            else
            {
                string displayText = _text.Length == 0 ? " " : _text;
                Size ts = TextRenderer.MeasureText(displayText, Font,
                    new Size(textW, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
                bodyH = ts.Height + Theme.S(2);
            }
            _textRect = new Rectangle(PadX, PadY, textW, bodyH);

            int y = PadY + bodyH;
            if (_hasSources)
            {
                // 0.5.36：整体下移，「来源」这行从 8.25pt 抬到 9.5pt 后需要更多呼吸空间。
                _sepY = y + Theme.S(8);
                _lblY = y + Theme.S(13);
                _chipTop = y + Theme.S(32);

                int x = PadX;
                int cy = _chipTop;
                int rows = 1;
                // 胶囊底色跟着气泡底色走（用户气泡紫底 / AI 气泡灰底），
                // 否则圆角外侧会露出黑角 —— 见 SourceChip.BackFill 的注释。
                Color chipBg = IsUser ? Theme.UserBubbleBg : Theme.Bg;
                for (int i = 0; i < _chips.Count; i++)
                {
                    SourceChip c = _chips[i];
                    c.BackFill = chipBg;
                    if (x > PadX && x + c.Width > width - PadX) { x = PadX; cy += ChipRowH; rows++; }
                    c.Location = new Point(x, cy);
                    x += c.Width + Theme.S(8);
                }
                if (_linkChip != null)
                {
                    _linkChip.BackFill = chipBg;
                    if (x > PadX && x + _linkChip.Width > width - PadX) { x = PadX; cy += ChipRowH; rows++; }
                    _linkChip.Location = new Point(x, cy);
                    x += _linkChip.Width + Theme.S(8);
                }
                _chipRows = rows;
                Height = _chipTop + (rows - 1) * ChipRowH + ChipH + PadY;
            }
            else
            {
                Height = PadY * 2 + bodyH;
            }

            _actionTop = Height - PadY + Theme.S(2);
            Height = _actionTop + ActionH + PadY;

            // 动作行右对齐，宽度按文字实测。位置只在自绘里用到，不存在"子控件被父容器裁掉"的问题。
            int aw = ActionWidth();
            _actionRect = new Rectangle(Width - PadX - aw, _actionTop, aw, ActionH);
            Invalidate();
        }


        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath p = BubblePath(r, IsUser))
            {
                Color fill = IsUser ? Theme.UserBubbleBg : Theme.Bg;
                using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
            }

            if (_thinking && _text.Length == 0)
            {
                DrawDots(g);
            }
            else if (_doc != null)
            {
                // 正文：整份 markdown 由同一引擎绘制（标题、列表、表格、代码块都在里面）。
                _doc.Draw(g, _textRect.X, _textRect.Y, _textRect.Width);
            }
            else if (_text.Length > 0)
            {
                // 纯文本：用户自己提的问题，或红字报错。
                Color fore = _errorText ? Theme.Danger : (IsUser ? Theme.UserBubbleText : Theme.Text);
                TextRenderer.DrawText(g, _text, Font, _textRect, fore,
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            }

            if (_hasSources)
            {
                using (Pen pen = new Pen(Theme.Line2, Theme.LineW))
                {
                    pen.DashStyle = DashStyle.Dash;
                    g.DrawLine(pen, PadX, _sepY, Width - PadX, _sepY);
                }
                TextRenderer.DrawText(g, "来源", Theme.FontSmall, new Rectangle(PadX, _lblY, Width - PadX * 2, Theme.S(17)),
                    Theme.Text3, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);

            }

            // 动作行：有内容才画「复制」。空气泡（正在思考）不显示任何动作。
            if (_text.Length > 0 && _actionRect.Width > 0)
            {
                Color fore = _actionHover ? Theme.PrimaryHover : Theme.Primary;
                TextRenderer.DrawText(g, "复制", Theme.FontSmall, _actionRect, fore,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                    TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            bool on = _text.Length > 0 && _actionRect.Contains(e.Location);
            if (on != _actionHover)
            {
                _actionHover = on;
                Cursor = on ? Cursors.Hand : Cursors.Default;
                Invalidate(_actionRect);
            }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (_actionHover)
            {
                _actionHover = false;
                Cursor = Cursors.Default;
                Invalidate(_actionRect);
            }
            base.OnMouseLeave(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && _text.Length > 0 && _actionRect.Contains(e.Location))
                CopyMessage();
            base.OnMouseUp(e);
        }

        private void DrawDots(Graphics g)
        {
            int x = _textRect.X + Theme.S(2);
            int y = _textRect.Y + (_textRect.Height - Theme.S(6)) / 2;
            for (int i = 0; i < 3; i++)
            {
                double a = (i == _phase) ? 1.0 : 0.32;
                Color c = Shape.Blend(Theme.Bg, Theme.Primary, a);
                using (SolidBrush b = new SolidBrush(c)) g.FillEllipse(b, x + i * Theme.S(9), y, Theme.S(6), Theme.S(6));
            }
            if (!string.IsNullOrEmpty(_thinkingText))
            {
                Rectangle tr = new Rectangle(x + Theme.S(32), _textRect.Y, Math.Max(Theme.S(60), _textRect.Width - Theme.S(34)), _textRect.Height);
                TextRenderer.DrawText(g, _thinkingText, Theme.FontSmall, tr, Theme.Text2,
                    TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            }
        }

        // 三角角：用户右下小圆角，AI 左下小圆角
        private static GraphicsPath BubblePath(Rectangle r, bool user)
        {
            GraphicsPath p = new GraphicsPath();
            int big = Radius * 2;
            int small = Tail * 2;
            p.AddArc(r.X, r.Y, big, big, 180, 90);
            p.AddArc(r.Right - big, r.Y, big, big, 270, 90);
            int br = user ? small : big;
            p.AddArc(r.Right - br, r.Bottom - br, br, br, 0, 90);
            int bl = user ? big : small;
            p.AddArc(r.X, r.Bottom - bl, bl, bl, 90, 90);
            p.CloseFigure();
            return p;
        }
    }
}
