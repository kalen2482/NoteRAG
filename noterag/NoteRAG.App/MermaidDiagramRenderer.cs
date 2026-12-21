using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace NoteRAG.App
{
    /// <summary>
    /// 纯本地离线 Mermaid 图表渲染器（基于 GDI+）：
    /// 支持 flowchart / graph（LR / RL / TD / TB / BT）、sequenceDiagram 与 pie，
    /// 直接生成抗锯齿 PNG 嵌入 OneNote 原生 &lt;one:Image&gt;。
    /// </summary>
    public static class MermaidDiagramRenderer
    {
        private static readonly Color CanvasColor = Color.White;
        private static readonly Color NodeFillColor = Color.FromArgb(243, 238, 255);   // #F3EEFF
        private static readonly Color NodeBorderColor = Color.FromArgb(139, 124, 246); // #8B7CF6
        private static readonly Color TextColor = Color.FromArgb(30, 41, 59);          // #1E293B
        private static readonly Color LineColor = Color.FromArgb(71, 85, 105);         // #475569
        private static readonly Color PillBorderColor = Color.FromArgb(203, 213, 225); // #CBD5E1
        private static readonly Color[] PiePalette = new Color[]
        {
            Color.FromArgb(124, 58, 237),
            Color.FromArgb(59, 130, 246),
            Color.FromArgb(16, 185, 129),
            Color.FromArgb(245, 158, 11),
            Color.FromArgb(239, 68, 68),
            Color.FromArgb(236, 72, 153),
            Color.FromArgb(20, 184, 166),
            Color.FromArgb(99, 102, 241)
        };

        public static string TryBuildMermaidImageOe(string mermaidCode)
        {
            int w, h;
            byte[] png = TryRenderPng(mermaidCode, out w, out h);
            if (png == null || png.Length == 0) return null;
            return "<one:OE spaceBefore=\"6.0\" spaceAfter=\"6.0\"><one:Image format=\"png\"><one:Data>" +
                   Convert.ToBase64String(png) +
                   "</one:Data></one:Image></one:OE>";
        }

        public static byte[] TryRenderPng(string mermaidCode, out int width, out int height)
        {
            width = 0;
            height = 0;
            if (string.IsNullOrWhiteSpace(mermaidCode)) return null;

            try
            {
                string[] rawLines = mermaidCode.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
                List<string> lines = new List<string>();
                for (int i = 0; i < rawLines.Length; i++)
                {
                    string ln = rawLines[i].Trim();
                    if (string.IsNullOrEmpty(ln) || ln.StartsWith("%%")) continue;
                    lines.Add(ln);
                }
                if (lines.Count == 0) return null;

                string head = lines[0];
                Match fm = Regex.Match(head, @"^(?:flowchart|graph)(?:\s+(LR|RL|TD|TB|BT))?\b", RegexOptions.IgnoreCase);
                if (fm.Success)
                {
                    string dir = fm.Groups[1].Success ? fm.Groups[1].Value.ToUpperInvariant() : "TD";
                    return RenderFlowchartPng(dir, lines, out width, out height);
                }
                if (Regex.IsMatch(head, @"^sequenceDiagram\b", RegexOptions.IgnoreCase))
                {
                    return RenderSequencePng(lines, out width, out height);
                }
                if (Regex.IsMatch(head, @"^pie\b", RegexOptions.IgnoreCase))
                {
                    return RenderPiePng(lines, out width, out height);
                }
                return null;
            }
            catch
            {
                return null;
            }
        }

        // ---- 1. Flowchart / Graph 渲染 ----

        private enum NodeShape
        {
            Rect,
            Rounded,
            Stadium,
            Diamond,
            Circle
        }

        private sealed class FlowNode
        {
            public string Id;
            public string Label;
            public NodeShape Shape;
            public int Layer;
            public int Order;
            public RectangleF Bounds;
        }

        private sealed class FlowEdge
        {
            public string From;
            public string To;
            public string Label;
            public bool Dashed;
            public bool Thick;
            public bool Bidirectional;
            public bool ArrowEnd = true;
        }

        private static byte[] RenderFlowchartPng(string dir, List<string> lines, out int width, out int height)
        {
            width = 0;
            height = 0;

            Dictionary<string, FlowNode> nodeMap = new Dictionary<string, FlowNode>(StringComparer.Ordinal);
            List<FlowNode> nodeOrder = new List<FlowNode>();
            List<FlowEdge> edges = new List<FlowEdge>();

            for (int i = 1; i < lines.Count; i++)
            {
                string ln = lines[i];
                if (Regex.IsMatch(ln, @"^(?:subgraph\b|end\b|style\b|classDef\b|class\b|click\b|linkStyle\b|direction\b)", RegexOptions.IgnoreCase))
                    continue;
                ParseFlowchartLine(ln, nodeMap, nodeOrder, edges);
            }

            if (nodeOrder.Count == 0) return null;

            bool horizontal = (dir == "LR" || dir == "RL");
            bool reversed = (dir == "RL" || dir == "BT");

            // 拓扑分层（最长路径，带环路防御）
            Dictionary<string, List<string>> adj = new Dictionary<string, List<string>>(StringComparer.Ordinal);
            Dictionary<string, int> indeg = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int i = 0; i < nodeOrder.Count; i++)
            {
                adj[nodeOrder[i].Id] = new List<string>();
                indeg[nodeOrder[i].Id] = 0;
            }
            for (int i = 0; i < edges.Count; i++)
            {
                FlowEdge e = edges[i];
                if (e.From == e.To) continue;
                adj[e.From].Add(e.To);
                indeg[e.To] = indeg[e.To] + 1;
            }

            Queue<string> q = new Queue<string>();
            for (int i = 0; i < nodeOrder.Count; i++)
            {
                if (indeg[nodeOrder[i].Id] == 0) q.Enqueue(nodeOrder[i].Id);
            }
            HashSet<string> processed = new HashSet<string>(StringComparer.Ordinal);
            while (processed.Count < nodeOrder.Count)
            {
                if (q.Count == 0)
                {
                    for (int i = 0; i < nodeOrder.Count; i++)
                    {
                        if (!processed.Contains(nodeOrder[i].Id))
                        {
                            q.Enqueue(nodeOrder[i].Id);
                            break;
                        }
                    }
                }
                string u = q.Dequeue();
                if (!processed.Add(u)) continue;
                FlowNode un = nodeMap[u];
                List<string> nbrs = adj[u];
                for (int k = 0; k < nbrs.Count; k++)
                {
                    string v = nbrs[k];
                    if (processed.Contains(v)) continue; // 防环
                    FlowNode vn = nodeMap[v];
                    if (vn.Layer < un.Layer + 1) vn.Layer = un.Layer + 1;
                    indeg[v] = indeg[v] - 1;
                    if (indeg[v] <= 0) q.Enqueue(v);
                }
            }

            int maxLayer = 0;
            for (int i = 0; i < nodeOrder.Count; i++)
                if (nodeOrder[i].Layer > maxLayer) maxLayer = nodeOrder[i].Layer;

            if (reversed)
            {
                for (int i = 0; i < nodeOrder.Count; i++)
                    nodeOrder[i].Layer = maxLayer - nodeOrder[i].Layer;
            }

            List<FlowNode>[] layers = new List<FlowNode>[maxLayer + 1];
            for (int l = 0; l <= maxLayer; l++) layers[l] = new List<FlowNode>();
            for (int i = 0; i < nodeOrder.Count; i++)
                layers[nodeOrder[i].Layer].Add(nodeOrder[i]);

            using (Font nodeFont = CreateUiFont(10.5f, FontStyle.Regular))
            using (Font edgeFont = CreateUiFont(8.5f, FontStyle.Regular))
            using (Bitmap probeBmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
            using (Graphics probeG = Graphics.FromImage(probeBmp))
            using (StringFormat centerFmt = CreateCenterFormat())
            {
                ConfigureDiagramGraphics(probeG);

                for (int i = 0; i < nodeOrder.Count; i++)
                {
                    FlowNode n = nodeOrder[i];
                    SizeF sz = probeG.MeasureString(n.Label, nodeFont, 260, centerFmt);
                    float w = Math.Max(104f, sz.Width + 28f);
                    float h = Math.Max(44f, sz.Height + 18f);
                    if (n.Shape == NodeShape.Diamond)
                    {
                        w = Math.Max(116f, sz.Width * 1.45f + 26f);
                        h = Math.Max(62f, sz.Height * 1.65f + 20f);
                    }
                    else if (n.Shape == NodeShape.Circle)
                    {
                        float d = Math.Max(w, h + 16f);
                        w = d;
                        h = d;
                    }
                    n.Bounds = new RectangleF(0f, 0f, (float)Math.Ceiling(w), (float)Math.Ceiling(h));
                }

                float layerGap = horizontal ? 56f : 48f;
                float crossGap = 28f;
                float pad = 26f;

                float[] layerMainSize = new float[maxLayer + 1];
                float[] layerCrossTotal = new float[maxLayer + 1];
                float maxCrossTotal = 0f;

                for (int l = 0; l <= maxLayer; l++)
                {
                    List<FlowNode> row = layers[l];
                    for (int k = 0; k < row.Count; k++)
                    {
                        float mSz = horizontal ? row[k].Bounds.Width : row[k].Bounds.Height;
                        float cSz = horizontal ? row[k].Bounds.Height : row[k].Bounds.Width;
                        if (mSz > layerMainSize[l]) layerMainSize[l] = mSz;
                        layerCrossTotal[l] += cSz;
                        if (k > 0) layerCrossTotal[l] += crossGap;
                    }
                    if (layerCrossTotal[l] > maxCrossTotal) maxCrossTotal = layerCrossTotal[l];
                }

                float totalMain = 0f;
                for (int l = 0; l <= maxLayer; l++)
                {
                    totalMain += layerMainSize[l];
                    if (l > 0) totalMain += layerGap;
                }

                float mainCursor = pad;
                for (int l = 0; l <= maxLayer; l++)
                {
                    List<FlowNode> row = layers[l];
                    float crossCursor = pad + (maxCrossTotal - layerCrossTotal[l]) * 0.5f;
                    for (int k = 0; k < row.Count; k++)
                    {
                        FlowNode n = row[k];
                        float w = n.Bounds.Width;
                        float h = n.Bounds.Height;
                        if (horizontal)
                        {
                            float x = mainCursor + (layerMainSize[l] - w) * 0.5f;
                            n.Bounds = new RectangleF(x, crossCursor, w, h);
                            crossCursor += h + crossGap;
                        }
                        else
                        {
                            float y = mainCursor + (layerMainSize[l] - h) * 0.5f;
                            n.Bounds = new RectangleF(crossCursor, y, w, h);
                            crossCursor += w + crossGap;
                        }
                    }
                    mainCursor += layerMainSize[l] + layerGap;
                }

                int bmpW = (int)Math.Ceiling((horizontal ? totalMain : maxCrossTotal) + pad * 2f);
                int bmpH = (int)Math.Ceiling((horizontal ? maxCrossTotal : totalMain) + pad * 2f);
                bmpW = Math.Max(120, bmpW);
                bmpH = Math.Max(80, bmpH);

                using (Bitmap bmp = new Bitmap(bmpW, bmpH, PixelFormat.Format32bppArgb))
                using (Graphics g = Graphics.FromImage(bmp))
                using (Brush nodeFill = new SolidBrush(NodeFillColor))
                using (Pen nodePen = new Pen(NodeBorderColor, 1.6f))
                using (Brush textBrush = new SolidBrush(TextColor))
                using (Brush pillBrush = new SolidBrush(CanvasColor))
                using (Pen pillPen = new Pen(PillBorderColor, 1.0f))
                using (Brush lineBrush = new SolidBrush(LineColor))
                {
                    ConfigureDiagramGraphics(g);
                    g.Clear(CanvasColor);

                    // 先画连线，再画节点，最后画边标签
                    List<Tuple<PointF, string>> pendingLabels = new List<Tuple<PointF, string>>();
                    for (int i = 0; i < edges.Count; i++)
                    {
                        FlowEdge e = edges[i];
                        FlowNode src = nodeMap[e.From];
                        FlowNode dst = nodeMap[e.To];
                        PointF labelPos;
                        DrawFlowEdge(g, src, dst, e, horizontal, lineBrush, out labelPos);
                        if (!string.IsNullOrEmpty(e.Label))
                            pendingLabels.Add(Tuple.Create(labelPos, e.Label));
                    }

                    for (int i = 0; i < nodeOrder.Count; i++)
                    {
                        DrawFlowNode(g, nodeOrder[i], nodeFill, nodePen, textBrush, nodeFont, centerFmt);
                    }

                    for (int i = 0; i < pendingLabels.Count; i++)
                    {
                        PointF lp = pendingLabels[i].Item1;
                        string lbl = pendingLabels[i].Item2;
                        SizeF lsz = g.MeasureString(lbl, edgeFont, 180, centerFmt);
                        RectangleF pill = new RectangleF(lp.X - lsz.Width * 0.5f - 6f, lp.Y - lsz.Height * 0.5f - 2f, lsz.Width + 12f, lsz.Height + 4f);
                        FillAndDrawRoundedRect(g, pill, 5f, pillBrush, pillPen);
                        g.DrawString(lbl, edgeFont, textBrush, pill, centerFmt);
                    }

                    using (MemoryStream ms = new MemoryStream())
                    {
                        bmp.Save(ms, ImageFormat.Png);
                        width = bmpW;
                        height = bmpH;
                        return ms.ToArray();
                    }
                }
            }
        }

        private static void DrawFlowNode(Graphics g, FlowNode node, Brush fill, Pen border, Brush textBrush, Font font, StringFormat fmt)
        {
            RectangleF r = node.Bounds;
            if (node.Shape == NodeShape.Diamond)
            {
                PointF[] pts = new PointF[]
                {
                    new PointF(r.X + r.Width * 0.5f, r.Y),
                    new PointF(r.Right, r.Y + r.Height * 0.5f),
                    new PointF(r.X + r.Width * 0.5f, r.Bottom),
                    new PointF(r.X, r.Y + r.Height * 0.5f)
                };
                g.FillPolygon(fill, pts);
                g.DrawPolygon(border, pts);
            }
            else if (node.Shape == NodeShape.Circle)
            {
                g.FillEllipse(fill, r);
                g.DrawEllipse(border, r);
            }
            else
            {
                float radius = node.Shape == NodeShape.Stadium ? Math.Min(r.Height * 0.5f, 22f)
                    : (node.Shape == NodeShape.Rounded ? 10f : 4f);
                FillAndDrawRoundedRect(g, r, radius, fill, border);
            }

            RectangleF textRect = new RectangleF(r.X + 6f, r.Y + 4f, Math.Max(10f, r.Width - 12f), Math.Max(10f, r.Height - 8f));
            g.DrawString(node.Label, font, textBrush, textRect, fmt);
        }

        private static void DrawFlowEdge(Graphics g, FlowNode src, FlowNode dst, FlowEdge edge, bool horizontal, Brush arrowBrush, out PointF labelPos)
        {
            PointF p1, p2, c1, c2;
            bool reverseDir = horizontal ? (src.Bounds.X >= dst.Bounds.X) : (src.Bounds.Y >= dst.Bounds.Y);
            bool skipLayers = Math.Abs(dst.Layer - src.Layer) > 1;

            if (horizontal)
            {
                if (!reverseDir)
                {
                    p1 = new PointF(src.Bounds.Right, src.Bounds.Y + src.Bounds.Height * 0.5f);
                    p2 = new PointF(dst.Bounds.X, dst.Bounds.Y + dst.Bounds.Height * 0.5f);
                }
                else
                {
                    p1 = new PointF(src.Bounds.X + src.Bounds.Width * 0.5f, src.Bounds.Bottom);
                    p2 = new PointF(dst.Bounds.X + dst.Bounds.Width * 0.5f, dst.Bounds.Bottom);
                }
            }
            else
            {
                if (!reverseDir)
                {
                    p1 = new PointF(src.Bounds.X + src.Bounds.Width * 0.5f, src.Bounds.Bottom);
                    p2 = new PointF(dst.Bounds.X + dst.Bounds.Width * 0.5f, dst.Bounds.Y);
                }
                else
                {
                    p1 = new PointF(src.Bounds.Right, src.Bounds.Y + src.Bounds.Height * 0.5f);
                    p2 = new PointF(dst.Bounds.Right, dst.Bounds.Y + dst.Bounds.Height * 0.5f);
                }
            }

            float penW = edge.Thick ? 2.5f : 1.55f;
            using (Pen pen = new Pen(LineColor, penW))
            {
                if (edge.Dashed) pen.DashPattern = new float[] { 4f, 3f };
                pen.LineJoin = LineJoin.Round;

                if (reverseDir)
                {
                    float bulge = 28f;
                    if (horizontal)
                    {
                        float lowY = Math.Max(p1.Y, p2.Y) + bulge;
                        c1 = new PointF(p1.X, lowY);
                        c2 = new PointF(p2.X, lowY);
                    }
                    else
                    {
                        float rightX = Math.Max(p1.X, p2.X) + bulge;
                        c1 = new PointF(rightX, p1.Y);
                        c2 = new PointF(rightX, p2.Y);
                    }
                    g.DrawBezier(pen, p1, c1, c2, p2);
                    labelPos = new PointF((p1.X + 3f * c1.X + 3f * c2.X + p2.X) / 8f, (p1.Y + 3f * c1.Y + 3f * c2.Y + p2.Y) / 8f);
                    if (edge.ArrowEnd) DrawArrowHead(g, arrowBrush, c2, p2);
                    if (edge.Bidirectional) DrawArrowHead(g, arrowBrush, c1, p1);
                }
                else if (skipLayers || (horizontal && Math.Abs(p1.Y - p2.Y) > 3f) || (!horizontal && Math.Abs(p1.X - p2.X) > 3f))
                {
                    float dx = p2.X - p1.X;
                    float dy = p2.Y - p1.Y;
                    if (horizontal)
                    {
                        c1 = new PointF(p1.X + dx * 0.48f, p1.Y);
                        c2 = new PointF(p2.X - dx * 0.48f, p2.Y);
                    }
                    else
                    {
                        c1 = new PointF(p1.X, p1.Y + dy * 0.48f);
                        c2 = new PointF(p2.X, p2.Y - dy * 0.48f);
                    }
                    g.DrawBezier(pen, p1, c1, c2, p2);
                    labelPos = new PointF((p1.X + p2.X) * 0.5f, (p1.Y + p2.Y) * 0.5f);
                    if (edge.ArrowEnd) DrawArrowHead(g, arrowBrush, c2, p2);
                    if (edge.Bidirectional) DrawArrowHead(g, arrowBrush, c1, p1);
                }
                else
                {
                    g.DrawLine(pen, p1, p2);
                    labelPos = new PointF((p1.X + p2.X) * 0.5f, (p1.Y + p2.Y) * 0.5f);
                    if (edge.ArrowEnd) DrawArrowHead(g, arrowBrush, p1, p2);
                    if (edge.Bidirectional) DrawArrowHead(g, arrowBrush, p2, p1);
                }
            }
        }

        private static void DrawArrowHead(Graphics g, Brush brush, PointF from, PointF tip)
        {
            double angle = Math.Atan2(tip.Y - from.Y, tip.X - from.X);
            const double size = 8.5;
            const double spread = 0.42;
            PointF pLeft = new PointF((float)(tip.X - size * Math.Cos(angle - spread)), (float)(tip.Y - size * Math.Sin(angle - spread)));
            PointF pRight = new PointF((float)(tip.X - size * Math.Cos(angle + spread)), (float)(tip.Y - size * Math.Sin(angle + spread)));
            g.FillPolygon(brush, new PointF[] { tip, pLeft, pRight });
        }

        private static void ParseFlowchartLine(string ln, Dictionary<string, FlowNode> nodeMap, List<FlowNode> nodeOrder, List<FlowEdge> edges)
        {
            // 按顺序切分 [节点表达式] ([边运算符] [节点表达式])* ; 同时支持 `A & B --> C`
            int pos = 0;
            List<string> leftGroup = ParseNodeChainToken(ln, ref pos, nodeMap, nodeOrder);
            if (leftGroup.Count == 0) return;

            while (pos < ln.Length)
            {
                FlowEdge tmpl;
                if (!TryParseEdgeConnector(ln, ref pos, out tmpl)) break;
                List<string> rightGroup = ParseNodeChainToken(ln, ref pos, nodeMap, nodeOrder);
                if (rightGroup.Count == 0) break;

                for (int a = 0; a < leftGroup.Count; a++)
                {
                    for (int b = 0; b < rightGroup.Count; b++)
                    {
                        edges.Add(new FlowEdge
                        {
                            From = leftGroup[a],
                            To = rightGroup[b],
                            Label = tmpl.Label,
                            Dashed = tmpl.Dashed,
                            Thick = tmpl.Thick,
                            Bidirectional = tmpl.Bidirectional,
                            ArrowEnd = tmpl.ArrowEnd
                        });
                    }
                }
                leftGroup = rightGroup;
            }
        }

        private static List<string> ParseNodeChainToken(string s, ref int pos, Dictionary<string, FlowNode> nodeMap, List<FlowNode> nodeOrder)
        {
            List<string> ids = new List<string>();
            while (pos < s.Length)
            {
                while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
                string id = ParseSingleNodeSpec(s, ref pos, nodeMap, nodeOrder);
                if (string.IsNullOrEmpty(id)) break;
                ids.Add(id);

                int save = pos;
                while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
                if (pos < s.Length && s[pos] == '&')
                {
                    pos++;
                    continue;
                }
                pos = save;
                break;
            }
            return ids;
        }

        private static string ParseSingleNodeSpec(string s, ref int pos, Dictionary<string, FlowNode> nodeMap, List<FlowNode> nodeOrder)
        {
            if (pos >= s.Length) return null;
            int idStart = pos;
            while (pos < s.Length && (char.IsLetterOrDigit(s[pos]) || s[pos] == '_' || s[pos] == '.')) pos++;
            if (pos == idStart) return null;

            string id = s.Substring(idStart, pos - idStart);
            string label = null;
            NodeShape shape = NodeShape.Rect;

            if (pos < s.Length)
            {
                if (pos + 1 < s.Length && s[pos] == '(' && s[pos + 1] == '(')
                {
                    shape = NodeShape.Circle;
                    label = ReadDelimitedLabel(s, ref pos, "((", "))");
                }
                else if (pos + 1 < s.Length && s[pos] == '(' && s[pos + 1] == '[')
                {
                    shape = NodeShape.Stadium;
                    label = ReadDelimitedLabel(s, ref pos, "([", "])");
                }
                else if (pos + 1 < s.Length && s[pos] == '[' && s[pos + 1] == '(')
                {
                    shape = NodeShape.Rounded;
                    label = ReadDelimitedLabel(s, ref pos, "[(", ")]");
                }
                else if (s[pos] == '[')
                {
                    shape = NodeShape.Rect;
                    label = ReadDelimitedLabel(s, ref pos, "[", "]");
                }
                else if (s[pos] == '(')
                {
                    shape = NodeShape.Rounded;
                    label = ReadDelimitedLabel(s, ref pos, "(", ")");
                }
                else if (s[pos] == '{')
                {
                    shape = NodeShape.Diamond;
                    label = ReadDelimitedLabel(s, ref pos, "{", "}");
                }
            }

            // 忽略可选 :::className 后缀
            if (pos + 2 < s.Length && s[pos] == ':' && s[pos + 1] == ':' && s[pos + 2] == ':')
            {
                pos += 3;
                while (pos < s.Length && (char.IsLetterOrDigit(s[pos]) || s[pos] == '_' || s[pos] == '-')) pos++;
            }

            FlowNode node;
            if (!nodeMap.TryGetValue(id, out node))
            {
                node = new FlowNode { Id = id, Label = string.IsNullOrEmpty(label) ? id : label, Shape = shape, Order = nodeOrder.Count };
                nodeMap[id] = node;
                nodeOrder.Add(node);
            }
            else if (!string.IsNullOrEmpty(label))
            {
                node.Label = label;
                node.Shape = shape;
            }
            return id;
        }

        private static string ReadDelimitedLabel(string s, ref int pos, string open, string close)
        {
            if (pos + open.Length > s.Length) return null;
            pos += open.Length;
            int idx = s.IndexOf(close, pos, StringComparison.Ordinal);
            if (idx < 0)
            {
                pos -= open.Length;
                return null;
            }
            string raw = s.Substring(pos, idx - pos).Trim();
            pos = idx + close.Length;
            if (raw.Length >= 2 && ((raw[0] == '"' && raw[raw.Length - 1] == '"') || (raw[0] == '\'' && raw[raw.Length - 1] == '\'')))
                raw = raw.Substring(1, raw.Length - 2);
            raw = raw.Replace("<br/>", "\n").Replace("<br>", "\n").Replace("\\n", "\n");
            return raw;
        }

        private static bool TryParseEdgeConnector(string s, ref int pos, out FlowEdge edge)
        {
            edge = null;
            while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
            if (pos >= s.Length) return false;

            string rem = s.Substring(pos);
            // 常见模式：<-->, -.->, -.-, ==>, ===, -->, ---, 以及 -- text -->, -. text .->, == text ==>
            Match m = Regex.Match(rem, @"^(<)?(--+|==+|-\.-?)(?:\s+([^-\.=<>|][^<>|\n]*?)\s*(?:--+>|==+>|\.-+>|---))?(>)?(?:\s*\|([^|]+)\|)?");
            if (!m.Success) return false;

            string token = m.Groups[0].Value;
            // 确保确实遇到了连接符字符（-, =, .）而非空匹配
            if (token.IndexOf('-') < 0 && token.IndexOf('=') < 0) return false;

            pos += token.Length;
            string mid = m.Groups[2].Value;
            bool hasLeftArrow = m.Groups[1].Success;
            bool hasRightArrow = m.Groups[4].Success || token.IndexOf('>') >= 0;
            string lbl = m.Groups[5].Success ? m.Groups[5].Value.Trim() : (m.Groups[3].Success ? m.Groups[3].Value.Trim() : "");
            if (lbl.Length >= 2 && ((lbl[0] == '"' && lbl[lbl.Length - 1] == '"') || (lbl[0] == '\'' && lbl[lbl.Length - 1] == '\'')))
                lbl = lbl.Substring(1, lbl.Length - 2);

            edge = new FlowEdge
            {
                Label = lbl,
                Dashed = mid.IndexOf('.') >= 0,
                Thick = mid.IndexOf('=') >= 0,
                Bidirectional = hasLeftArrow && hasRightArrow,
                ArrowEnd = hasRightArrow
            };
            return true;
        }

        // ---- 2. SequenceDiagram 渲染 ----

        private sealed class SeqMsg
        {
            public string From;
            public string To;
            public string Text;
            public bool Dashed;
        }

        private static byte[] RenderSequencePng(List<string> lines, out int width, out int height)
        {
            width = 0;
            height = 0;
            List<string> participants = new List<string>();
            Dictionary<string, string> labels = new Dictionary<string, string>(StringComparer.Ordinal);
            List<SeqMsg> msgs = new List<SeqMsg>();

            for (int i = 1; i < lines.Count; i++)
            {
                string ln = lines[i];
                Match pm = Regex.Match(ln, @"^(?:participant|actor)\s+([^\s]+)(?:\s+as\s+(.+))?$", RegexOptions.IgnoreCase);
                if (pm.Success)
                {
                    string pid = pm.Groups[1].Value.Trim();
                    string plbl = pm.Groups[2].Success ? pm.Groups[2].Value.Trim() : pid;
                    if (!labels.ContainsKey(pid)) participants.Add(pid);
                    labels[pid] = plbl;
                    continue;
                }
                Match mm = Regex.Match(ln, @"^([^\s:-]+)\s*(-->>|->>|-->|->)\s*([^\s:]+)\s*:\s*(.*)$");
                if (mm.Success)
                {
                    string f = mm.Groups[1].Value.Trim();
                    string op = mm.Groups[2].Value;
                    string t = mm.Groups[3].Value.Trim();
                    string txt = mm.Groups[4].Value.Trim();
                    if (!labels.ContainsKey(f)) { participants.Add(f); labels[f] = f; }
                    if (!labels.ContainsKey(t)) { participants.Add(t); labels[t] = t; }
                    msgs.Add(new SeqMsg { From = f, To = t, Text = txt, Dashed = op.StartsWith("--") });
                }
            }

            if (participants.Count == 0 || msgs.Count == 0) return null;

            const float colGap = 155f;
            const float boxW = 112f;
            const float boxH = 38f;
            const float pad = 26f;
            const float msgStep = 48f;

            int bmpW = (int)Math.Ceiling((participants.Count - 1) * colGap + boxW + pad * 2f);
            int bmpH = (int)Math.Ceiling(pad * 2f + boxH * 2f + 36f + msgs.Count * msgStep);

            using (Font boxFont = CreateUiFont(10f, FontStyle.Bold))
            using (Font msgFont = CreateUiFont(9.5f, FontStyle.Regular))
            using (Bitmap bmp = new Bitmap(bmpW, bmpH, PixelFormat.Format32bppArgb))
            using (Graphics g = Graphics.FromImage(bmp))
            using (Brush fill = new SolidBrush(NodeFillColor))
            using (Pen border = new Pen(NodeBorderColor, 1.5f))
            using (Brush txtBrush = new SolidBrush(TextColor))
            using (Pen lifePen = new Pen(PillBorderColor, 1.3f))
            using (Brush arrowBrush = new SolidBrush(LineColor))
            using (StringFormat fmt = CreateCenterFormat())
            {
                ConfigureDiagramGraphics(g);
                g.Clear(CanvasColor);
                lifePen.DashPattern = new float[] { 4f, 4f };

                Dictionary<string, float> centerX = new Dictionary<string, float>(StringComparer.Ordinal);
                float topY = pad;
                float botY = bmpH - pad - boxH;

                for (int i = 0; i < participants.Count; i++)
                {
                    string pid = participants[i];
                    float x = pad + i * colGap;
                    float cx = x + boxW * 0.5f;
                    centerX[pid] = cx;

                    g.DrawLine(lifePen, cx, topY + boxH, cx, botY);
                    RectangleF topR = new RectangleF(x, topY, boxW, boxH);
                    RectangleF botR = new RectangleF(x, botY, boxW, boxH);
                    FillAndDrawRoundedRect(g, topR, 6f, fill, border);
                    FillAndDrawRoundedRect(g, botR, 6f, fill, border);
                    g.DrawString(labels[pid], boxFont, txtBrush, topR, fmt);
                    g.DrawString(labels[pid], boxFont, txtBrush, botR, fmt);
                }

                float curY = topY + boxH + 34f;
                for (int i = 0; i < msgs.Count; i++)
                {
                    SeqMsg m = msgs[i];
                    float x1 = centerX[m.From];
                    float x2 = centerX[m.To];
                    using (Pen mp = new Pen(LineColor, 1.5f))
                    {
                        if (m.Dashed) mp.DashPattern = new float[] { 4f, 3f };
                        if (Math.Abs(x1 - x2) < 2f)
                        {
                            g.DrawLines(mp, new PointF[] { new PointF(x1, curY), new PointF(x1 + 34f, curY), new PointF(x1 + 34f, curY + 20f), new PointF(x1, curY + 20f) });
                            DrawArrowHead(g, arrowBrush, new PointF(x1 + 20f, curY + 20f), new PointF(x1, curY + 20f));
                        }
                        else
                        {
                            g.DrawLine(mp, x1, curY, x2, curY);
                            DrawArrowHead(g, arrowBrush, new PointF(x1, curY), new PointF(x2, curY));
                        }
                    }
                    if (!string.IsNullOrEmpty(m.Text))
                    {
                        float lx = (x1 + x2) * 0.5f;
                        if (Math.Abs(x1 - x2) < 2f) lx = x1 + 44f;
                        RectangleF lr = new RectangleF(lx - 110f, curY - 22f, 220f, 18f);
                        g.DrawString(m.Text, msgFont, txtBrush, lr, fmt);
                    }
                    curY += msgStep;
                }

                using (MemoryStream ms = new MemoryStream())
                {
                    bmp.Save(ms, ImageFormat.Png);
                    width = bmpW;
                    height = bmpH;
                    return ms.ToArray();
                }
            }
        }

        // ---- 3. Pie Chart 渲染 ----

        private static byte[] RenderPiePng(List<string> lines, out int width, out int height)
        {
            width = 0;
            height = 0;
            string title = "";
            List<KeyValuePair<string, double>> items = new List<KeyValuePair<string, double>>();
            double total = 0;

            for (int i = 1; i < lines.Count; i++)
            {
                string ln = lines[i];
                Match tm = Regex.Match(ln, @"^title\s+(.+)$", RegexOptions.IgnoreCase);
                if (tm.Success) { title = tm.Groups[1].Value.Trim(); continue; }
                Match dm = Regex.Match(ln, @"^""([^""]+)""\s*:\s*([0-9]+(?:\.[0-9]+)?)$");
                if (dm.Success)
                {
                    double val;
                    if (double.TryParse(dm.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out val) && val > 0)
                    {
                        items.Add(new KeyValuePair<string, double>(dm.Groups[1].Value, val));
                        total += val;
                    }
                }
            }
            if (items.Count == 0 || total <= 0) return null;

            const int bmpW = 460;
            int bmpH = Math.Max(220, 68 + items.Count * 26);

            using (Font titleFont = CreateUiFont(11.5f, FontStyle.Bold))
            using (Font legFont = CreateUiFont(9.5f, FontStyle.Regular))
            using (Bitmap bmp = new Bitmap(bmpW, bmpH, PixelFormat.Format32bppArgb))
            using (Graphics g = Graphics.FromImage(bmp))
            using (Brush txtBrush = new SolidBrush(TextColor))
            {
                ConfigureDiagramGraphics(g);
                g.Clear(CanvasColor);

                float topOffset = 20f;
                if (!string.IsNullOrEmpty(title))
                {
                    g.DrawString(title, titleFont, txtBrush, 20f, 14f);
                    topOffset = 46f;
                }

                RectangleF pieRect = new RectangleF(28f, topOffset, 156f, 156f);
                float startAngle = -90f;
                for (int i = 0; i < items.Count; i++)
                {
                    float sweep = (float)(items[i].Value / total * 360.0);
                    Color col = PiePalette[i % PiePalette.Length];
                    using (Brush sb = new SolidBrush(col))
                    using (Pen wp = new Pen(CanvasColor, 1.5f))
                    {
                        g.FillPie(sb, pieRect.X, pieRect.Y, pieRect.Width, pieRect.Height, startAngle, sweep);
                        g.DrawPie(wp, pieRect, startAngle, sweep);
                    }
                    float ly = topOffset + 8f + i * 24f;
                    using (Brush sb = new SolidBrush(col))
                        g.FillRectangle(sb, 212f, ly + 2f, 12f, 12f);
                    string pct = (items[i].Value / total * 100.0).ToString("0.0", CultureInfo.InvariantCulture) + "%";
                    g.DrawString(items[i].Key + " (" + pct + ")", legFont, txtBrush, 232f, ly - 1f);
                    startAngle += sweep;
                }

                using (MemoryStream ms = new MemoryStream())
                {
                    bmp.Save(ms, ImageFormat.Png);
                    width = bmpW;
                    height = bmpH;
                    return ms.ToArray();
                }
            }
        }

        // ---- 通用绘图辅助 ----

        private static Font CreateUiFont(float size, FontStyle style)
        {
            string[] fams = new string[] { "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI" };
            for (int i = 0; i < fams.Length; i++)
            {
                try
                {
                    return new Font(fams[i], size, style, GraphicsUnit.Pixel);
                }
                catch { }
            }
            return new Font(FontFamily.GenericSansSerif, size, style, GraphicsUnit.Pixel);
        }

        private static StringFormat CreateCenterFormat()
        {
            StringFormat fmt = new StringFormat();
            fmt.Alignment = StringAlignment.Center;
            fmt.LineAlignment = StringAlignment.Center;
            return fmt;
        }

        private static void ConfigureDiagramGraphics(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.PageUnit = GraphicsUnit.Pixel;
        }

        private static void FillAndDrawRoundedRect(Graphics g, RectangleF r, float radius, Brush fill, Pen border)
        {
            float d = Math.Min(Math.Min(r.Width, r.Height), radius * 2f);
            using (GraphicsPath path = new GraphicsPath())
            {
                if (d <= 0.5f)
                {
                    path.AddRectangle(r);
                }
                else
                {
                    path.AddArc(r.X, r.Y, d, d, 180f, 90f);
                    path.AddArc(r.Right - d, r.Y, d, d, 270f, 90f);
                    path.AddArc(r.Right - d, r.Bottom - d, d, d, 0f, 90f);
                    path.AddArc(r.X, r.Bottom - d, d, d, 90f, 90f);
                    path.CloseFigure();
                }
                g.FillPath(fill, path);
                g.DrawPath(border, path);
            }
        }
    }
}
