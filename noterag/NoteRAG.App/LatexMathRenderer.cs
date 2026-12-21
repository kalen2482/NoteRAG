using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Text;

namespace NoteRAG.App
{
    /// <summary>
    /// 纯本地离线 LaTeX 公式渲染器（基于 GDI+ 盒子排版引擎）：
    /// 支持上下堆叠求和/求积极限、真分式横线、根号上横线、上下标、自适应括号与多行公式，
    /// 输出清晰高对比度 PNG 供 OneNote 以原生 &lt;one:Image&gt; 居中展示。
    /// </summary>
    public static class LatexMathRenderer
    {
        private const float BaseFontSize = 17.5f;
        private const float ScriptScale = 0.68f;
        private const float FracScale = 0.88f;
        private const float BigOpScale = 1.72f;
        private const float MinFontSize = 8.5f;

        private static readonly Color CanvasColor = Color.White;
        private static readonly Color InkColor = Color.FromArgb(30, 41, 59); // #1E293B

        public static string TryBuildFormulaImageOe(string latex)
        {
            int w, h;
            byte[] png = TryRenderPng(latex, out w, out h);
            if (png == null || png.Length == 0) return null;
            return "<one:OE alignment=\"center\" spaceBefore=\"8.0\" spaceAfter=\"8.0\"><one:Image format=\"png\"><one:Data>" +
                   Convert.ToBase64String(png) +
                   "</one:Data></one:Image></one:OE>";
        }

        public static byte[] TryRenderPng(string latex, out int width, out int height)
        {
            width = 0;
            height = 0;
            if (string.IsNullOrWhiteSpace(latex)) return null;

            string cleaned = NormalizeInput(latex);
            if (string.IsNullOrEmpty(cleaned)) return null;

            try
            {
                using (Bitmap probeBmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
                using (Graphics probeG = Graphics.FromImage(probeBmp))
                {
                    ConfigureGraphics(probeG);
                    MathLayoutCtx ctx = new MathLayoutCtx(probeG);
                    try
                    {
                        MathBox box = ParseTopLevel(ctx, cleaned, BaseFontSize);
                        if (box == null || box.Width <= 0.5f || (box.Ascent + box.Descent) <= 0.5f)
                            return null;

                        const float padX = 24f;
                        const float padY = 14f;
                        int bmpW = Math.Max(48, (int)Math.Ceiling(box.Width + padX * 2f));
                        int bmpH = Math.Max(36, (int)Math.Ceiling(box.Ascent + box.Descent + padY * 2f));

                        using (Bitmap bmp = new Bitmap(bmpW, bmpH, PixelFormat.Format32bppArgb))
                        using (Graphics g = Graphics.FromImage(bmp))
                        using (Brush inkBrush = new SolidBrush(InkColor))
                        using (Pen inkPen = new Pen(InkColor, 1.35f))
                        {
                            ConfigureGraphics(g);
                            g.Clear(CanvasColor);
                            ctx.DrawGraphics = g;
                            ctx.InkBrush = inkBrush;
                            ctx.InkPen = inkPen;

                            float baselineY = padY + box.Ascent;
                            box.Draw(ctx, padX, baselineY);

                            using (MemoryStream ms = new MemoryStream())
                            {
                                bmp.Save(ms, ImageFormat.Png);
                                width = bmpW;
                                height = bmpH;
                                return ms.ToArray();
                            }
                        }
                    }
                    finally
                    {
                        ctx.Dispose();
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        private static void ConfigureGraphics(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.PageUnit = GraphicsUnit.Pixel;
        }

        private static string NormalizeInput(string raw)
        {
            string s = (raw ?? "").Trim();
            if (s.StartsWith("$$") && s.EndsWith("$$") && s.Length >= 4)
                s = s.Substring(2, s.Length - 4).Trim();
            else if (s.StartsWith("$") && s.EndsWith("$") && s.Length >= 2)
                s = s.Substring(1, s.Length - 2).Trim();
            s = s.Replace("\r\n", "\n").Replace('\r', '\n').Trim();
            return s;
        }

        // ---- 排版上下文与字体度量 ----

        private sealed class MathLayoutCtx : IDisposable
        {
            public readonly Graphics MeasureGraphics;
            public readonly StringFormat Format;
            public readonly FontFamily MathFamily;
            public readonly FontFamily TextFamily;
            private readonly bool _ownsMathFamily;
            private readonly bool _ownsTextFamily;
            private readonly Dictionary<string, Font> _fontCache = new Dictionary<string, Font>(StringComparer.Ordinal);

            public Graphics DrawGraphics;
            public Brush InkBrush;
            public Pen InkPen;

            public MathLayoutCtx(Graphics measureGraphics)
            {
                MeasureGraphics = measureGraphics;
                Format = new StringFormat(StringFormat.GenericTypographic);
                Format.FormatFlags = StringFormatFlags.NoWrap | StringFormatFlags.NoClip | StringFormatFlags.MeasureTrailingSpaces;
                MathFamily = PickFontFamily(new string[] { "Cambria Math", "Times New Roman", "Segoe UI Symbol" }, FontFamily.GenericSerif, out _ownsMathFamily);
                TextFamily = PickFontFamily(new string[] { "Microsoft YaHei UI", "Segoe UI", "Times New Roman" }, FontFamily.GenericSansSerif, out _ownsTextFamily);
            }

            private static FontFamily PickFontFamily(string[] names, FontFamily fallback, out bool owned)
            {
                for (int i = 0; i < names.Length; i++)
                {
                    try
                    {
                        FontFamily ff = new FontFamily(names[i]);
                        if (ff.IsStyleAvailable(FontStyle.Regular))
                        {
                            owned = true;
                            return ff;
                        }
                        ff.Dispose();
                    }
                    catch { }
                }
                owned = false;
                return fallback;
            }

            public Font GetFont(bool useTextFont, float size, FontStyle style)
            {
                float clamped = Math.Max(MinFontSize, (float)Math.Round(size * 2f) / 2f);
                FontFamily fam = useTextFont ? TextFamily : MathFamily;
                FontStyle actualStyle = fam.IsStyleAvailable(style) ? style : FontStyle.Regular;
                string key = (useTextFont ? "T:" : "M:") + clamped.ToString("0.0", CultureInfo.InvariantCulture) + ":" + ((int)actualStyle);
                Font cached;
                if (_fontCache.TryGetValue(key, out cached)) return cached;
                Font f = new Font(fam, clamped, actualStyle, GraphicsUnit.Pixel);
                _fontCache[key] = f;
                return f;
            }

            public void GetMetrics(Font font, out float ascentPx, out float descentPx)
            {
                FontFamily ff = font.FontFamily;
                int em = Math.Max(1, ff.GetEmHeight(font.Style));
                ascentPx = font.Size * ff.GetCellAscent(font.Style) / em;
                descentPx = font.Size * ff.GetCellDescent(font.Style) / em;
            }

            public float MeasureAdvance(Font font, string text)
            {
                if (string.IsNullOrEmpty(text)) return 0f;
                SizeF sz = MeasureGraphics.MeasureString(text, font, 4096, Format);
                return Math.Max(1f, sz.Width);
            }

            public void Dispose()
            {
                foreach (Font f in _fontCache.Values)
                {
                    try { f.Dispose(); } catch { }
                }
                _fontCache.Clear();
                if (_ownsMathFamily && MathFamily != null) { try { MathFamily.Dispose(); } catch { } }
                if (_ownsTextFamily && TextFamily != null) { try { TextFamily.Dispose(); } catch { } }
                try { Format.Dispose(); } catch { }
            }
        }

        // ---- 盒子模型 ----

        private enum MathAtomKind
        {
            Ordinary,
            BinaryOp,
            Relation,
            Open,
            Close,
            Punct,
            BigOp
        }

        private abstract class MathBox
        {
            public float Width;
            public float Ascent;
            public float Descent;
            public MathAtomKind AtomKind = MathAtomKind.Ordinary;
            public bool IsTallBigOp;
            public bool UseStackedLimits;

            public float Height { get { return Ascent + Descent; } }
            public abstract void Draw(MathLayoutCtx ctx, float x, float baselineY);
        }

        private sealed class SpaceBox : MathBox
        {
            public SpaceBox(float w) { Width = Math.Max(0f, w); }
            public override void Draw(MathLayoutCtx ctx, float x, float baselineY) { }
        }

        private sealed class GlyphBox : MathBox
        {
            public readonly string Text;
            public readonly Font Font;
            public readonly float YOffset;

            public GlyphBox(MathLayoutCtx ctx, string text, Font font, MathAtomKind kind, float yOffset)
            {
                Text = text ?? "";
                Font = font;
                AtomKind = kind;
                YOffset = yOffset;

                float asc, desc;
                ctx.GetMetrics(font, out asc, out desc);
                // Cambria Math / 字体内部行高常偏大，收敛为紧致字形盒以免行距与分数虚高
                float tightAsc = asc * 0.78f;
                float tightDesc = desc * 0.72f;
                if (Text == "∑" || Text == "∏" || Text == "∐" || Text == "⋃" || Text == "⋂" || Text == "∫" || Text == "∬" || Text == "∮")
                {
                    tightAsc = asc * 0.70f;
                    tightDesc = desc * 0.56f;
                }
                Ascent = Math.Max(2f, tightAsc - yOffset);
                Descent = Math.Max(1f, tightDesc + yOffset);
                Width = ctx.MeasureAdvance(font, Text);
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float asc, desc;
                ctx.GetMetrics(Font, out asc, out desc);
                float topY = baselineY + YOffset - asc;
                ctx.DrawGraphics.DrawString(Text, Font, ctx.InkBrush, x, topY, ctx.Format);
            }
        }

        private sealed class RowBox : MathBox
        {
            private readonly List<MathBox> _items = new List<MathBox>();
            private readonly List<float> _offsets = new List<float>();

            public RowBox(float fontSize, List<MathBox> rawItems)
            {
                float x = 0f;
                float maxAsc = fontSize * 0.55f;
                float maxDesc = fontSize * 0.18f;

                MathBox prev = null;
                for (int i = 0; i < rawItems.Count; i++)
                {
                    MathBox cur = rawItems[i];
                    if (cur == null) continue;

                    float gap = ComputeGap(prev, cur, fontSize);
                    x += gap;
                    _items.Add(cur);
                    _offsets.Add(x);
                    x += cur.Width;

                    if (cur.Ascent > maxAsc) maxAsc = cur.Ascent;
                    if (cur.Descent > maxDesc) maxDesc = cur.Descent;
                    if (!(cur is SpaceBox)) prev = cur;
                }

                Width = x;
                Ascent = maxAsc;
                Descent = maxDesc;
                if (_items.Count == 1)
                {
                    AtomKind = _items[0].AtomKind;
                    IsTallBigOp = _items[0].IsTallBigOp;
                    UseStackedLimits = _items[0].UseStackedLimits;
                }
            }

            private static float ComputeGap(MathBox prev, MathBox cur, float fontSize)
            {
                if (prev == null) return 0f;
                if (prev is SpaceBox || cur is SpaceBox) return 0f;

                if (cur.AtomKind == MathAtomKind.Relation || prev.AtomKind == MathAtomKind.Relation)
                    return fontSize * 0.28f;
                if (cur.AtomKind == MathAtomKind.BinaryOp)
                {
                    if (prev.AtomKind == MathAtomKind.Open || prev.AtomKind == MathAtomKind.BinaryOp || prev.AtomKind == MathAtomKind.Relation)
                        return fontSize * 0.04f;
                    return fontSize * 0.22f;
                }
                if (prev.AtomKind == MathAtomKind.BinaryOp)
                {
                    return fontSize * 0.16f;
                }
                if (prev.AtomKind == MathAtomKind.Punct)
                    return fontSize * 0.16f;
                if (prev.AtomKind == MathAtomKind.BigOp && cur.AtomKind != MathAtomKind.Close)
                    return fontSize * 0.18f;
                return fontSize * 0.04f;
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                for (int i = 0; i < _items.Count; i++)
                    _items[i].Draw(ctx, x + _offsets[i], baselineY);
            }
        }

        private sealed class FracBox : MathBox
        {
            private readonly MathBox _num;
            private readonly MathBox _den;
            private readonly float _axisOffset;
            private readonly float _pad;
            private readonly float _lineWidth;

            public FracBox(MathBox num, MathBox den, float fontSize)
            {
                _num = num ?? new SpaceBox(fontSize * 0.4f);
                _den = den ?? new SpaceBox(fontSize * 0.4f);
                _axisOffset = fontSize * 0.29f;
                float gap = Math.Max(3f, fontSize * 0.20f);
                _pad = Math.Max(4f, fontSize * 0.22f);
                _lineWidth = Math.Max(1.1f, fontSize * 0.072f);

                float innerW = Math.Max(_num.Width, _den.Width);
                Width = innerW + _pad * 2f;
                Ascent = _axisOffset + gap + _num.Descent + _num.Ascent;
                Descent = Math.Max(fontSize * 0.2f, (gap + _den.Ascent + _den.Descent) - _axisOffset);
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float axisY = baselineY - _axisOffset;
                float gap = Math.Max(3f, _axisOffset * 0.68f);

                float numBaseY = axisY - gap - _num.Descent;
                float numX = x + (Width - _num.Width) * 0.5f;
                _num.Draw(ctx, numX, numBaseY);

                using (Pen barPen = new Pen(InkColor, _lineWidth))
                {
                    ctx.DrawGraphics.DrawLine(barPen, x + 1f, axisY, x + Width - 1f, axisY);
                }

                float denBaseY = axisY + gap + _den.Ascent;
                float denX = x + (Width - _den.Width) * 0.5f;
                _den.Draw(ctx, denX, denBaseY);
            }
        }

        private sealed class StackedLimitsBox : MathBox
        {
            private readonly MathBox _op;
            private readonly MathBox _sub;
            private readonly MathBox _sup;
            private readonly float _gap;

            public StackedLimitsBox(MathBox op, MathBox sub, MathBox sup, float fontSize)
            {
                _op = op;
                _sub = sub;
                _sup = sup;
                _gap = Math.Max(2f, fontSize * 0.14f);
                AtomKind = MathAtomKind.BigOp;

                float w = _op.Width;
                if (_sub != null && _sub.Width > w) w = _sub.Width;
                if (_sup != null && _sup.Width > w) w = _sup.Width;
                Width = w + fontSize * 0.08f;

                Ascent = _op.Ascent + (_sup != null ? (_gap + _sup.Ascent + _sup.Descent) : 0f);
                Descent = _op.Descent + (_sub != null ? (_gap + _sub.Ascent + _sub.Descent) : 0f);
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float opX = x + (Width - _op.Width) * 0.5f;
                _op.Draw(ctx, opX, baselineY);

                if (_sup != null)
                {
                    float supX = x + (Width - _sup.Width) * 0.5f;
                    float supBaseY = baselineY - _op.Ascent - _gap - _sup.Descent;
                    _sup.Draw(ctx, supX, supBaseY);
                }

                if (_sub != null)
                {
                    float subX = x + (Width - _sub.Width) * 0.5f;
                    float subBaseY = baselineY + _op.Descent + _gap + _sub.Ascent;
                    _sub.Draw(ctx, subX, subBaseY);
                }
            }
        }

        private sealed class ScriptsBox : MathBox
        {
            private readonly MathBox _base;
            private readonly MathBox _sub;
            private readonly MathBox _sup;
            private readonly float _supRaise;
            private readonly float _subDrop;
            private readonly float _kern;

            public ScriptsBox(MathBox baseBox, MathBox sub, MathBox sup, float fontSize)
            {
                _base = baseBox;
                _sub = sub;
                _sup = sup;
                _kern = fontSize * 0.05f;
                _supRaise = Math.Max(fontSize * 0.36f, _base.Ascent * 0.58f);
                _subDrop = Math.Max(fontSize * 0.18f, _base.Descent + fontSize * 0.12f);

                float scriptW = 0f;
                if (_sub != null) scriptW = Math.Max(scriptW, _sub.Width);
                if (_sup != null) scriptW = Math.Max(scriptW, _sup.Width);
                Width = _base.Width + (scriptW > 0f ? _kern + scriptW : 0f);

                float asc = _base.Ascent;
                if (_sup != null) asc = Math.Max(asc, _supRaise + _sup.Ascent);
                float desc = _base.Descent;
                if (_sub != null) desc = Math.Max(desc, _subDrop + _sub.Descent);
                Ascent = asc;
                Descent = desc;
                AtomKind = _base.AtomKind;
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                _base.Draw(ctx, x, baselineY);
                float sx = x + _base.Width + _kern;
                if (_sup != null) _sup.Draw(ctx, sx, baselineY - _supRaise);
                if (_sub != null) _sub.Draw(ctx, sx, baselineY + _subDrop);
            }
        }

        private sealed class SqrtBox : MathBox
        {
            private readonly MathBox _inner;
            private readonly MathBox _index;
            private readonly float _hookW;
            private readonly float _padTop;
            private readonly float _padRight;
            private readonly float _lineW;

            public SqrtBox(MathBox inner, MathBox index, float fontSize)
            {
                _inner = inner ?? new SpaceBox(fontSize * 0.4f);
                _index = index;
                _lineW = Math.Max(1.1f, fontSize * 0.072f);
                _padTop = Math.Max(3.5f, fontSize * 0.22f);
                _padRight = Math.Max(3f, fontSize * 0.15f);
                float baseHook = Math.Max(9f, fontSize * 0.58f);
                _hookW = _index != null ? Math.Max(baseHook, _index.Width + fontSize * 0.32f) : baseHook;

                Width = _hookW + _inner.Width + _padRight;
                Ascent = _inner.Ascent + _padTop + _lineW;
                if (_index != null)
                    Ascent = Math.Max(Ascent, (_inner.Ascent + _inner.Descent) * 0.42f + _index.Height);
                Descent = Math.Max(_inner.Descent, fontSize * 0.15f);
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float topY = baselineY - _inner.Ascent - _padTop;
                float botY = baselineY + _inner.Descent;
                float midY = topY + (botY - topY) * 0.56f;
                float elbowX = x + _hookW * 0.36f;
                float dipX = x + _hookW * 0.62f;
                float joinX = x + _hookW;

                using (Pen pen = new Pen(InkColor, _lineW))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    pen.LineJoin = LineJoin.Round;
                    PointF[] pts = new PointF[]
                    {
                        new PointF(x + 1f, midY),
                        new PointF(elbowX, midY - 1f),
                        new PointF(dipX, botY),
                        new PointF(joinX, topY),
                        new PointF(x + Width, topY)
                    };
                    ctx.DrawGraphics.DrawLines(pen, pts);
                }

                if (_index != null)
                {
                    float idxX = x + Math.Max(1f, (elbowX - _index.Width) * 0.5f);
                    float idxBaseY = midY - 3f - _index.Descent;
                    _index.Draw(ctx, idxX, idxBaseY);
                }

                _inner.Draw(ctx, joinX + 1.5f, baselineY);
            }
        }

        private sealed class StretchedDelimBox : MathBox
        {
            private readonly string _left;
            private readonly string _right;
            private readonly MathBox _inner;
            private readonly float _delimW;
            private readonly float _strokeW;

            public StretchedDelimBox(string left, string right, MathBox inner, float fontSize)
            {
                _left = left ?? "";
                _right = right ?? "";
                _inner = inner ?? new SpaceBox(fontSize * 0.2f);
                _strokeW = Math.Max(1.2f, fontSize * 0.075f);
                _delimW = Math.Max(7f, fontSize * 0.42f);

                float leftW = string.IsNullOrEmpty(_left) || _left == "." ? 0f : _delimW;
                float rightW = string.IsNullOrEmpty(_right) || _right == "." ? 0f : _delimW;
                Width = leftW + _inner.Width + rightW;
                Ascent = _inner.Ascent + fontSize * 0.12f;
                Descent = _inner.Descent + fontSize * 0.12f;
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float topY = baselineY - Ascent + 1.5f;
                float botY = baselineY + Descent - 1.5f;
                float curX = x;

                if (!string.IsNullOrEmpty(_left) && _left != ".")
                {
                    DrawDelim(ctx.DrawGraphics, _left, curX, topY, botY, _delimW, _strokeW, true);
                    curX += _delimW;
                }
                _inner.Draw(ctx, curX, baselineY);
                curX += _inner.Width;
                if (!string.IsNullOrEmpty(_right) && _right != ".")
                {
                    DrawDelim(ctx.DrawGraphics, _right, curX, topY, botY, _delimW, _strokeW, false);
                }
            }

            private static void DrawDelim(Graphics g, string sym, float x, float topY, float botY, float w, float strokeW, bool isLeft)
            {
                using (Pen p = new Pen(InkColor, strokeW))
                {
                    p.StartCap = LineCap.Round;
                    p.EndCap = LineCap.Round;
                    float midY = (topY + botY) * 0.5f;
                    float pad = 2f;
                    if (sym == "(" || sym == ")")
                    {
                        float outerX = isLeft ? (x + w - pad) : (x + pad);
                        float ctrlX = isLeft ? (x + pad * 0.4f) : (x + w - pad * 0.4f);
                        g.DrawBezier(p, outerX, topY, ctrlX, topY + (botY - topY) * 0.25f, ctrlX, botY - (botY - topY) * 0.25f, outerX, botY);
                    }
                    else if (sym == "[" || sym == "]")
                    {
                        float spineX = isLeft ? (x + w * 0.45f) : (x + w * 0.55f);
                        float tipX = isLeft ? (x + w - pad) : (x + pad);
                        g.DrawLines(p, new PointF[] { new PointF(tipX, topY), new PointF(spineX, topY), new PointF(spineX, botY), new PointF(tipX, botY) });
                    }
                    else if (sym == "{" || sym == "}")
                    {
                        float midTip = isLeft ? (x + pad * 0.5f) : (x + w - pad * 0.5f);
                        float spineX = x + w * 0.5f;
                        float endTip = isLeft ? (x + w - pad) : (x + pad);
                        g.DrawBezier(p, endTip, topY, spineX, topY, spineX, midY, midTip, midY);
                        g.DrawBezier(p, midTip, midY, spineX, midY, spineX, botY, endTip, botY);
                    }
                    else
                    {
                        float cx = x + w * 0.5f;
                        g.DrawLine(p, cx, topY, cx, botY);
                    }
                }
            }
        }

        private sealed class MultiLineBox : MathBox
        {
            private readonly List<MathBox> _rows;
            private readonly float _lineGap;
            private readonly bool _centerRows;

            public MultiLineBox(List<MathBox> rows, float fontSize, bool centerRows)
            {
                _rows = rows;
                _lineGap = Math.Max(6f, fontSize * 0.42f);
                _centerRows = centerRows;

                float maxW = 0f;
                float totalH = 0f;
                for (int i = 0; i < _rows.Count; i++)
                {
                    if (_rows[i].Width > maxW) maxW = _rows[i].Width;
                    totalH += _rows[i].Height;
                    if (i > 0) totalH += _lineGap;
                }
                Width = maxW;
                Ascent = totalH * 0.5f + fontSize * 0.24f;
                Descent = totalH - Ascent;
            }

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float topY = baselineY - Ascent;
                for (int i = 0; i < _rows.Count; i++)
                {
                    MathBox row = _rows[i];
                    float rowBaseY = topY + row.Ascent;
                    float rowX = _centerRows ? (x + (Width - row.Width) * 0.5f) : x;
                    row.Draw(ctx, rowX, rowBaseY);
                    topY += row.Height + _lineGap;
                }
            }
        }

        private sealed class MatrixBox : MathBox
        {
            private readonly List<List<MathBox>> _grid;
            private readonly float[] _colWidths;
            private readonly float[] _rowAscents;
            private readonly float[] _rowDescents;
            private readonly float _colGap;
            private readonly float _rowGap;

            public MatrixBox(List<List<MathBox>> grid, float fontSize, bool rightAlignFirst)
            {
                _grid = grid;
                _colGap = fontSize * 0.65f;
                _rowGap = fontSize * 0.40f;

                int cols = 0;
                for (int r = 0; r < grid.Count; r++)
                    if (grid[r].Count > cols) cols = grid[r].Count;

                _colWidths = new float[cols];
                _rowAscents = new float[grid.Count];
                _rowDescents = new float[grid.Count];

                float totalH = 0f;
                for (int r = 0; r < grid.Count; r++)
                {
                    float maxA = fontSize * 0.55f;
                    float maxD = fontSize * 0.20f;
                    for (int c = 0; c < grid[r].Count; c++)
                    {
                        MathBox cell = grid[r][c];
                        if (cell.Width > _colWidths[c]) _colWidths[c] = cell.Width;
                        if (cell.Ascent > maxA) maxA = cell.Ascent;
                        if (cell.Descent > maxD) maxD = cell.Descent;
                    }
                    _rowAscents[r] = maxA;
                    _rowDescents[r] = maxD;
                    totalH += maxA + maxD + (r > 0 ? _rowGap : 0f);
                }

                float totalW = 0f;
                for (int c = 0; c < cols; c++)
                {
                    totalW += _colWidths[c];
                    if (c > 0) totalW += _colGap;
                }
                Width = totalW;
                Ascent = totalH * 0.5f + fontSize * 0.24f;
                Descent = totalH - Ascent;
                _rightAlignFirst = rightAlignFirst;
            }

            private readonly bool _rightAlignFirst;

            public override void Draw(MathLayoutCtx ctx, float x, float baselineY)
            {
                float topY = baselineY - Ascent;
                for (int r = 0; r < _grid.Count; r++)
                {
                    float rowBaseY = topY + _rowAscents[r];
                    float curX = x;
                    for (int c = 0; c < _grid[r].Count; c++)
                    {
                        MathBox cell = _grid[r][c];
                        float cellX = curX;
                        if (_rightAlignFirst && _grid[0].Count >= 2)
                            cellX = (c == 0) ? (curX + _colWidths[c] - cell.Width) : curX;
                        else
                            cellX = curX + (_colWidths[c] - cell.Width) * 0.5f;

                        cell.Draw(ctx, cellX, rowBaseY);
                        curX += _colWidths[c] + _colGap;
                    }
                    topY += _rowAscents[r] + _rowDescents[r] + _rowGap;
                }
            }
        }

        // ---- LaTeX 词法 + 递归下降解析器 ----

        private static readonly Dictionary<string, string> SymbolMap = BuildSymbolMap();
        private static readonly HashSet<string> UprightFuncs = new HashSet<string>(StringComparer.Ordinal)
        {
            "sin", "cos", "tan", "cot", "sec", "csc",
            "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
            "log", "ln", "lg", "exp", "max", "min", "sup", "inf",
            "det", "dim", "ker", "gcd", "mod", "arg", "deg", "Pr", "hom"
        };

        private static Dictionary<string, string> BuildSymbolMap()
        {
            Dictionary<string, string> d = new Dictionary<string, string>(StringComparer.Ordinal);
            d["alpha"] = "α"; d["beta"] = "β"; d["gamma"] = "γ"; d["delta"] = "δ";
            d["epsilon"] = "ϵ"; d["varepsilon"] = "ε"; d["zeta"] = "ζ"; d["eta"] = "η";
            d["theta"] = "θ"; d["vartheta"] = "ϑ"; d["iota"] = "ι"; d["kappa"] = "κ";
            d["lambda"] = "λ"; d["mu"] = "μ"; d["nu"] = "ν"; d["xi"] = "ξ";
            d["pi"] = "π"; d["varpi"] = "ϖ"; d["rho"] = "ρ"; d["varrho"] = "ϱ";
            d["sigma"] = "σ"; d["varsigma"] = "ς"; d["tau"] = "τ"; d["upsilon"] = "υ";
            d["phi"] = "ϕ"; d["varphi"] = "φ"; d["chi"] = "χ"; d["psi"] = "ψ";
            d["omega"] = "ω";
            d["Gamma"] = "Γ"; d["Delta"] = "Δ"; d["Theta"] = "Θ"; d["Lambda"] = "Λ";
            d["Xi"] = "Ξ"; d["Pi"] = "Π"; d["Sigma"] = "Σ"; d["Upsilon"] = "Υ";
            d["Phi"] = "Φ"; d["Psi"] = "Ψ"; d["Omega"] = "Ω";
            d["infty"] = "∞"; d["partial"] = "∂"; d["nabla"] = "∇";
            d["forall"] = "∀"; d["exists"] = "∃"; d["neg"] = "¬"; d["lnot"] = "¬";
            d["in"] = "∈"; d["notin"] = "∉"; d["ni"] = "∋";
            d["subset"] = "⊂"; d["subseteq"] = "⊆"; d["supset"] = "⊃"; d["supseteq"] = "⊇";
            d["cup"] = "∪"; d["cap"] = "∩"; d["emptyset"] = "∅"; d["varnothing"] = "∅";
            d["pm"] = "±"; d["mp"] = "∓"; d["times"] = "×"; d["div"] = "÷";
            d["cdot"] = "·"; d["cdots"] = "⋯"; d["ldots"] = "…"; d["dots"] = "…"; d["vdots"] = "⋮";
            d["le"] = "≤"; d["leq"] = "≤"; d["ge"] = "≥"; d["geq"] = "≥";
            d["ne"] = "≠"; d["neq"] = "≠"; d["approx"] = "≈"; d["equiv"] = "≡"; d["sim"] = "∼"; d["simeq"] = "≃"; d["cong"] = "≅";
            d["propto"] = "∝"; d["perp"] = "⊥"; d["parallel"] = "∥"; d["angle"] = "∠";
            d["to"] = "→"; d["rightarrow"] = "→"; d["leftarrow"] = "←"; d["leftrightarrow"] = "↔";
            d["Rightarrow"] = "⇒"; d["Leftarrow"] = "⇐"; d["Leftrightarrow"] = "⇔"; d["iff"] = "⇔"; d["implies"] = "⇒";
            d["mapsto"] = "↦"; d["uparrow"] = "↑"; d["downarrow"] = "↓";
            d["star"] = "★"; d["bullet"] = "•"; d["circ"] = "∘"; d["oplus"] = "⊕"; d["otimes"] = "⊗";
            d["{"] = "{"; d["}"] = "}"; d["%"] = "%"; d["$"] = "$"; d["&"] = "&"; d["#"] = "#"; d["_"] = "_";
            d["langle"] = "⟨"; d["rangle"] = "⟩"; d["lfloor"] = "⌊"; d["rfloor"] = "⌋"; d["lceil"] = "⌈"; d["rceil"] = "⌉";
            d["mid"] = "|"; d["Vert"] = "‖"; d["|"] = "‖";
            return d;
        }

        private static MathBox ParseTopLevel(MathLayoutCtx ctx, string expr, float fontSize)
        {
            string s = (expr ?? "").Trim();
            // 检查顶层环境 \begin{...}...\end{...}
            if (s.StartsWith(@"\begin{"))
            {
                int endEnvName = s.IndexOf('}');
                if (endEnvName > 7)
                {
                    string envName = s.Substring(7, endEnvName - 7).Trim();
                    string endTag = @"\end{" + envName + "}";
                    int endIdx = s.LastIndexOf(endTag, StringComparison.Ordinal);
                    if (endIdx > endEnvName)
                    {
                        string body = s.Substring(endEnvName + 1, endIdx - (endEnvName + 1)).Trim();
                        List<string> rawRows = SplitTopLevelRows(body);
                        List<List<MathBox>> grid = new List<List<MathBox>>();
                        for (int r = 0; r < rawRows.Count; r++)
                        {
                            List<string> cols = SplitTopLevelCols(rawRows[r]);
                            List<MathBox> cellBoxes = new List<MathBox>();
                            for (int c = 0; c < cols.Count; c++)
                                cellBoxes.Add(ParseSingleLine(ctx, cols[c].Trim(), fontSize));
                            grid.Add(cellBoxes);
                        }
                        bool isAlign = envName.StartsWith("align", StringComparison.OrdinalIgnoreCase);
                        MathBox mat = new MatrixBox(grid, fontSize, isAlign);
                        if (envName.Equals("cases", StringComparison.OrdinalIgnoreCase))
                            return new StretchedDelimBox("{", ".", mat, fontSize);
                        if (envName.Equals("pmatrix", StringComparison.OrdinalIgnoreCase))
                            return new StretchedDelimBox("(", ")", mat, fontSize);
                        if (envName.Equals("bmatrix", StringComparison.OrdinalIgnoreCase))
                            return new StretchedDelimBox("[", "]", mat, fontSize);
                        if (envName.Equals("vmatrix", StringComparison.OrdinalIgnoreCase))
                            return new StretchedDelimBox("|", "|", mat, fontSize);
                        return mat;
                    }
                }
            }

            List<string> lines = SplitTopLevelRows(s);
            if (lines.Count > 1)
            {
                List<MathBox> rowBoxes = new List<MathBox>();
                for (int i = 0; i < lines.Count; i++)
                {
                    string ln = lines[i].Trim();
                    if (string.IsNullOrEmpty(ln)) continue;
                    rowBoxes.Add(ParseSingleLine(ctx, ln, fontSize));
                }
                if (rowBoxes.Count == 1) return rowBoxes[0];
                if (rowBoxes.Count > 1) return new MultiLineBox(rowBoxes, fontSize, true);
            }

            return ParseSingleLine(ctx, s, fontSize);
        }

        private static List<string> SplitTopLevelRows(string s)
        {
            List<string> rows = new List<string>();
            StringBuilder cur = new StringBuilder();
            int depth = 0;
            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i];
                if (ch == '{') depth++;
                else if (ch == '}' && depth > 0) depth--;

                if (depth == 0 && ch == '\\' && i + 1 < s.Length && s[i + 1] == '\\')
                {
                    rows.Add(cur.ToString());
                    cur.Length = 0;
                    i++;
                    continue;
                }
                if (depth == 0 && ch == '\n')
                {
                    rows.Add(cur.ToString());
                    cur.Length = 0;
                    continue;
                }
                cur.Append(ch);
            }
            if (cur.Length > 0) rows.Add(cur.ToString());
            return rows;
        }

        private static List<string> SplitTopLevelCols(string s)
        {
            List<string> cols = new List<string>();
            StringBuilder cur = new StringBuilder();
            int depth = 0;
            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i];
                if (ch == '\\' && i + 1 < s.Length && s[i + 1] == '&')
                {
                    cur.Append(@"\&");
                    i++;
                    continue;
                }
                if (ch == '{') depth++;
                else if (ch == '}' && depth > 0) depth--;
                if (depth == 0 && ch == '&')
                {
                    cols.Add(cur.ToString());
                    cur.Length = 0;
                    continue;
                }
                cur.Append(ch);
            }
            cols.Add(cur.ToString());
            return cols;
        }

        private static MathBox ParseSingleLine(MathLayoutCtx ctx, string s, float fontSize)
        {
            int pos = 0;
            return ParseRowUntil(ctx, s, ref pos, fontSize, null);
        }

        private static MathBox ParseRowUntil(MathLayoutCtx ctx, string s, ref int pos, float fontSize, string stopCmd)
        {
            List<MathBox> items = new List<MathBox>();
            while (pos < s.Length)
            {
                char ch = s[pos];
                if (char.IsWhiteSpace(ch))
                {
                    pos++;
                    continue;
                }
                if (stopCmd == "}" && ch == '}')
                {
                    pos++;
                    break;
                }
                if (stopCmd == @"\right" && StartsWithCommand(s, pos, @"\right"))
                {
                    break;
                }

                MathBox atom = ParseAtomWithScripts(ctx, s, ref pos, fontSize);
                if (atom != null) items.Add(atom);
            }
            return new RowBox(fontSize, items);
        }

        private static bool StartsWithCommand(string s, int pos, string cmd)
        {
            if (pos + cmd.Length > s.Length) return false;
            if (!string.Equals(s.Substring(pos, cmd.Length), cmd, StringComparison.Ordinal)) return false;
            int after = pos + cmd.Length;
            return after >= s.Length || !char.IsLetter(s[after]);
        }

        private static MathBox ParseAtomWithScripts(MathLayoutCtx ctx, string s, ref int pos, float fontSize)
        {
            MathBox baseBox = ParsePrimaryAtom(ctx, s, ref pos, fontSize);
            if (baseBox == null) return null;

            MathBox subBox = null;
            MathBox supBox = null;
            float scriptSize = Math.Max(MinFontSize, fontSize * ScriptScale);

            for (int pass = 0; pass < 2; pass++)
            {
                SkipSpaces(s, ref pos);
                if (pos >= s.Length) break;
                if (s[pos] == '_' && subBox == null)
                {
                    pos++;
                    subBox = ParseScriptArg(ctx, s, ref pos, scriptSize);
                }
                else if (s[pos] == '^' && supBox == null)
                {
                    pos++;
                    supBox = ParseScriptArg(ctx, s, ref pos, scriptSize);
                }
                else break;
            }

            if (subBox == null && supBox == null) return baseBox;
            if (baseBox.UseStackedLimits)
                return new StackedLimitsBox(baseBox, subBox, supBox, fontSize);
            return new ScriptsBox(baseBox, subBox, supBox, fontSize);
        }

        private static MathBox ParseScriptArg(MathLayoutCtx ctx, string s, ref int pos, float scriptSize)
        {
            SkipSpaces(s, ref pos);
            if (pos >= s.Length) return null;
            if (s[pos] == '{')
            {
                pos++;
                return ParseRowUntil(ctx, s, ref pos, scriptSize, "}");
            }
            return ParsePrimaryAtom(ctx, s, ref pos, scriptSize);
        }

        private static string ReadBracedGroup(string s, ref int pos)
        {
            SkipSpaces(s, ref pos);
            if (pos >= s.Length) return "";
            if (s[pos] != '{')
            {
                if (s[pos] == '\\')
                {
                    int start = pos;
                    pos++;
                    while (pos < s.Length && char.IsLetter(s[pos])) pos++;
                    if (pos == start + 1 && pos < s.Length) pos++;
                    return s.Substring(start, pos - start);
                }
                return s[pos++].ToString();
            }
            pos++;
            int depth = 1;
            int contentStart = pos;
            while (pos < s.Length && depth > 0)
            {
                if (s[pos] == '\\' && pos + 1 < s.Length) { pos += 2; continue; }
                if (s[pos] == '{') depth++;
                else if (s[pos] == '}') depth--;
                if (depth > 0) pos++;
            }
            string inner = s.Substring(contentStart, pos - contentStart);
            if (pos < s.Length && s[pos] == '}') pos++;
            return inner;
        }

        private static string ReadBracketGroup(string s, ref int pos)
        {
            SkipSpaces(s, ref pos);
            if (pos >= s.Length || s[pos] != '[') return null;
            pos++;
            int start = pos;
            int depth = 0;
            while (pos < s.Length)
            {
                if (s[pos] == '{') depth++;
                else if (s[pos] == '}' && depth > 0) depth--;
                else if (s[pos] == ']' && depth == 0) break;
                pos++;
            }
            string inner = s.Substring(start, pos - start);
            if (pos < s.Length && s[pos] == ']') pos++;
            return inner;
        }

        private static MathBox ParsePrimaryAtom(MathLayoutCtx ctx, string s, ref int pos, float fontSize)
        {
            SkipSpaces(s, ref pos);
            if (pos >= s.Length) return null;

            char ch = s[pos];
            if (ch == '{')
            {
                pos++;
                return ParseRowUntil(ctx, s, ref pos, fontSize, "}");
            }

            if (ch == '\\')
            {
                pos++;
                if (pos >= s.Length) return null;
                if (!char.IsLetter(s[pos]))
                {
                    char symChar = s[pos++];
                    if (symChar == ',' || symChar == ':') return new SpaceBox(fontSize * 0.18f);
                    if (symChar == ';') return new SpaceBox(fontSize * 0.28f);
                    if (symChar == '!') return new SpaceBox(0f);
                    if (symChar == ' ') return new SpaceBox(fontSize * 0.25f);
                    string key = symChar.ToString();
                    string mapped;
                    if (SymbolMap.TryGetValue(key, out mapped))
                        return new GlyphBox(ctx, mapped, ctx.GetFont(false, fontSize, FontStyle.Regular), ClassifySymbol(mapped), 0f);
                    return new GlyphBox(ctx, key, ctx.GetFont(false, fontSize, FontStyle.Regular), MathAtomKind.Ordinary, 0f);
                }

                int cmdStart = pos;
                while (pos < s.Length && char.IsLetter(s[pos])) pos++;
                string cmd = s.Substring(cmdStart, pos - cmdStart);

                if (cmd == "frac" || cmd == "dfrac" || cmd == "tfrac")
                {
                    string numStr = ReadBracedGroup(s, ref pos);
                    string denStr = ReadBracedGroup(s, ref pos);
                    float fScale = cmd == "tfrac" ? 0.75f : FracScale;
                    float fSize = Math.Max(MinFontSize, fontSize * fScale);
                    MathBox numBox = ParseSingleLine(ctx, numStr, fSize);
                    MathBox denBox = ParseSingleLine(ctx, denStr, fSize);
                    return new FracBox(numBox, denBox, fontSize);
                }

                if (cmd == "sqrt")
                {
                    string opt = ReadBracketGroup(s, ref pos);
                    string body = ReadBracedGroup(s, ref pos);
                    MathBox inner = ParseSingleLine(ctx, body, fontSize);
                    MathBox idxBox = opt != null ? ParseSingleLine(ctx, opt, Math.Max(MinFontSize, fontSize * 0.58f)) : null;
                    return new SqrtBox(inner, idxBox, fontSize);
                }

                if (cmd == "left")
                {
                    string leftDelim = ReadDelimiterToken(s, ref pos);
                    MathBox inner = ParseRowUntil(ctx, s, ref pos, fontSize, @"\right");
                    string rightDelim = ".";
                    if (StartsWithCommand(s, pos, @"\right"))
                    {
                        pos += 6;
                        rightDelim = ReadDelimiterToken(s, ref pos);
                    }
                    return new StretchedDelimBox(leftDelim, rightDelim, inner, fontSize);
                }

                if (cmd == "text" || cmd == "textrm" || cmd == "mathrm" || cmd == "mbox" || cmd == "operatorname")
                {
                    string txt = ReadBracedGroup(s, ref pos);
                    return new GlyphBox(ctx, txt, ctx.GetFont(cmd == "text" || cmd == "textrm" || cmd == "mbox", fontSize, FontStyle.Regular), MathAtomKind.Ordinary, 0f);
                }
                if (cmd == "mathbf" || cmd == "textbf" || cmd == "boldsymbol")
                {
                    string txt = ReadBracedGroup(s, ref pos);
                    return new GlyphBox(ctx, txt, ctx.GetFont(false, fontSize, FontStyle.Bold), MathAtomKind.Ordinary, 0f);
                }
                if (cmd == "mathit" || cmd == "textit")
                {
                    string txt = ReadBracedGroup(s, ref pos);
                    return new GlyphBox(ctx, txt, ctx.GetFont(false, fontSize, FontStyle.Italic), MathAtomKind.Ordinary, 0f);
                }

                if (cmd == "sum" || cmd == "prod" || cmd == "coprod" || cmd == "bigcup" || cmd == "bigcap")
                {
                    string glyph = cmd == "sum" ? "∑" : (cmd == "prod" ? "∏" : (cmd == "coprod" ? "∐" : (cmd == "bigcup" ? "⋃" : "⋂")));
                    GlyphBox gBox = new GlyphBox(ctx, glyph, ctx.GetFont(false, fontSize * BigOpScale, FontStyle.Regular), MathAtomKind.BigOp, fontSize * 0.16f);
                    gBox.IsTallBigOp = true;
                    gBox.UseStackedLimits = true;
                    return gBox;
                }

                if (cmd == "lim")
                {
                    GlyphBox gBox = new GlyphBox(ctx, "lim", ctx.GetFont(false, fontSize, FontStyle.Regular), MathAtomKind.BigOp, 0f);
                    gBox.UseStackedLimits = true;
                    return gBox;
                }

                if (cmd == "int" || cmd == "iint" || cmd == "oint")
                {
                    string glyph = cmd == "iint" ? "∬" : (cmd == "oint" ? "∮" : "∫");
                    GlyphBox gBox = new GlyphBox(ctx, glyph, ctx.GetFont(false, fontSize * 1.85f, FontStyle.Regular), MathAtomKind.BigOp, fontSize * 0.18f);
                    gBox.IsTallBigOp = true;
                    gBox.UseStackedLimits = false;
                    return gBox;
                }

                if (cmd == "quad") return new SpaceBox(fontSize * 0.9f);
                if (cmd == "qquad") return new SpaceBox(fontSize * 1.8f);
                if (cmd == "limits" || cmd == "nolimits" || cmd == "displaystyle" || cmd == "textstyle")
                    return new SpaceBox(0f);

                if (UprightFuncs.Contains(cmd))
                    return new GlyphBox(ctx, cmd, ctx.GetFont(false, fontSize, FontStyle.Regular), MathAtomKind.Ordinary, 0f);

                string symVal;
                if (SymbolMap.TryGetValue(cmd, out symVal))
                    return new GlyphBox(ctx, symVal, ctx.GetFont(false, fontSize, FontStyle.Regular), ClassifySymbol(symVal), 0f);

                return new GlyphBox(ctx, cmd, ctx.GetFont(false, fontSize, FontStyle.Regular), MathAtomKind.Ordinary, 0f);
            }

            pos++;
            if (ch == '^' || ch == '_') return new SpaceBox(0f);
            bool isLatinVar = (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z');
            FontStyle st = isLatinVar ? FontStyle.Italic : FontStyle.Regular;
            bool useText = ch > 127 && ClassifySymbol(ch.ToString()) == MathAtomKind.Ordinary;
            return new GlyphBox(ctx, ch.ToString(), ctx.GetFont(useText, fontSize, st), ClassifyChar(ch), 0f);
        }

        private static string ReadDelimiterToken(string s, ref int pos)
        {
            SkipSpaces(s, ref pos);
            if (pos >= s.Length) return ".";
            if (s[pos] == '\\')
            {
                pos++;
                if (pos < s.Length && !char.IsLetter(s[pos]))
                    return s[pos++].ToString();
                int st = pos;
                while (pos < s.Length && char.IsLetter(s[pos])) pos++;
                string cmd = s.Substring(st, pos - st);
                if (cmd == "langle") return "⟨";
                if (cmd == "rangle") return "⟩";
                if (cmd == "Vert") return "|";
                return cmd;
            }
            return s[pos++].ToString();
        }

        private static MathAtomKind ClassifyChar(char c)
        {
            if (c == '=' || c == '<' || c == '>') return MathAtomKind.Relation;
            if (c == '+' || c == '-') return MathAtomKind.BinaryOp;
            if (c == '(' || c == '[') return MathAtomKind.Open;
            if (c == ')' || c == ']') return MathAtomKind.Close;
            if (c == ',' || c == ';' || c == ':') return MathAtomKind.Punct;
            return MathAtomKind.Ordinary;
        }

        private static MathAtomKind ClassifySymbol(string sym)
        {
            if (sym == "≤" || sym == "≥" || sym == "≠" || sym == "≈" || sym == "≡" || sym == "∼" || sym == "≃" ||
                sym == "≅" || sym == "∝" || sym == "∈" || sym == "∉" || sym == "∋" || sym == "⊂" || sym == "⊆" ||
                sym == "⊃" || sym == "⊇" || sym == "→" || sym == "←" || sym == "↔" || sym == "⇒" || sym == "⇐" ||
                sym == "⇔" || sym == "↦" || sym == "=")
                return MathAtomKind.Relation;
            if (sym == "±" || sym == "∓" || sym == "×" || sym == "÷" || sym == "·" || sym == "∪" || sym == "∩" ||
                sym == "⊕" || sym == "⊗" || sym == "∘" || sym == "+" || sym == "-")
                return MathAtomKind.BinaryOp;
            return MathAtomKind.Ordinary;
        }

        private static void SkipSpaces(string s, ref int pos)
        {
            while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
        }
    }
}
