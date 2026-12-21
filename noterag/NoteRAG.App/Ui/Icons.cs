using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace NoteRAG.App.Ui
{
    /// <summary>
    /// 自绘矢量图标（对应原型内联 SVG 语义），零外部图标库。
    /// 所有图标在 24x24 设计空间内构建 GraphicsPath，再按目标矩形等比缩放描边。
    /// </summary>
    public static class Icons
    {
        // 对话（气泡）
        public static void DrawChat(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddArc(3, 4, 4, 4, 180, 90);
            p.AddArc(17, 4, 4, 4, 270, 90);
            p.AddArc(17, 14, 4, 4, 0, 90);
            p.AddLine(19, 18, 10, 18);
            p.AddLine(10, 18, 7, 21);
            p.AddLine(7, 21, 7, 18);
            p.AddLine(7, 18, 5, 18);
            p.AddArc(3, 14, 4, 4, 90, 90);
            p.CloseFigure();
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 知识库（数据库）
        public static void DrawKnowledge(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddEllipse(4.5f, 2.5f, 15f, 6f);
            p.StartFigure();
            p.AddLine(4.5f, 5.5f, 4.5f, 18.5f);
            p.AddArc(4.5f, 15.5f, 15f, 6f, 180, 180);
            p.AddLine(19.5f, 18.5f, 19.5f, 5.5f);
            p.StartFigure();
            p.AddArc(4.5f, 9f, 15f, 6f, 0, 180);
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 设置（齿轮）
        public static void DrawSettings(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddEllipse(8.6f, 8.6f, 6.8f, 6.8f);
            p.StartFigure();
            p.AddLine(12, 2.5f, 12, 5.1f);
            p.AddLine(12, 18.9f, 12, 21.5f);
            p.AddLine(4.9f, 4.9f, 6.8f, 6.8f);
            p.AddLine(17.2f, 17.2f, 19.1f, 19.1f);
            p.AddLine(2.5f, 12, 5.1f, 12);
            p.AddLine(18.9f, 12, 21.5f, 12);
            p.AddLine(4.9f, 19.1f, 6.8f, 17.2f);
            p.AddLine(17.2f, 6.8f, 19.1f, 4.9f);
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 关于（信息）
        public static void DrawAbout(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddEllipse(3, 3, 18, 18);
            p.StartFigure();
            p.AddLine(12, 16.5f, 12, 11.2f);
            p.StartFigure();
            p.AddLine(12, 8.3f, 12, 8.4f);
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 发送（纸飞机）
        public static void DrawSend(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddLine(21, 4, 3, 11);
            p.AddLine(3, 11, 10.5f, 13);
            p.AddLine(10.5f, 13, 12.5f, 20);
            p.AddLine(12.5f, 20, 15, 14);
            p.AddLine(15, 14, 21, 4);
            p.CloseFigure();
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 引擎（刷新/循环箭头）
        public static void DrawEngine(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddArc(4, 4, 16, 16, 40, 280);
            p.StartFigure();
            p.AddLine(20.6f, 6.4f, 20.6f, 10f);
            p.AddLine(20.6f, 10f, 17f, 10f);
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 文件夹
        public static void DrawFolder(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddLine(3, 7, 10, 7);
            p.AddLine(10, 7, 12, 9.6f);
            p.AddLine(12, 9.6f, 21, 9.6f);
            p.AddLine(21, 9.6f, 21, 19);
            p.AddLine(21, 19, 3, 19);
            p.CloseFigure();
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 文档
        public static void DrawDoc(Graphics g, RectangleF r, Color c)
        {
            GraphicsPath p = new GraphicsPath();
            p.AddLine(6, 3, 14, 3);
            p.AddLine(14, 3, 18, 7);
            p.AddLine(18, 7, 18, 21);
            p.AddLine(18, 21, 6, 21);
            p.CloseFigure();
            p.StartFigure();
            p.AddLine(14, 3, 14, 7);
            p.AddLine(14, 7, 18, 7);
            Stroke(g, p, r, c, 1.7f);
            p.Dispose();
        }

        // 通用描边：把 24x24 设计空间路径缩放到目标矩形后描边。
        // 线宽必须跟着缩放走（width * s），否则 150% 屏上图标线条会偏细、和放大后的字重不匹配。
        private static void Stroke(Graphics g, GraphicsPath path24, RectangleF r, Color c, float width)
        {
            float s = Math.Min(r.Width, r.Height) / 24f;
            using (Matrix m = new Matrix())
            {
                m.Translate(r.X, r.Y);
                m.Scale(s, s);
                path24.Transform(m);
            }
            SmoothingMode old = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (Pen pen = new Pen(c, width * s))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                g.DrawPath(pen, path24);
            }
            g.SmoothingMode = old;
        }
    }
}
