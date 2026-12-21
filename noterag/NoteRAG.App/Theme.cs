using System;
using System.Drawing;

namespace NoteRAG.App
{
    /// <summary>
    /// 全局主题常量：配色、字体、圆角。
    /// 取值严格来自原型 design/NoteRAG-界面原型-v0.4.html 的 CSS :root。
    /// 界面代码禁止再出现 Color.FromArgb(...) 字面量，一律引用 Theme.*。
    /// </summary>
    public static class Theme
    {
        // ★ 版本号唯一来源：界面各处一律引用这里，不要再各自写死。
        // 以前左下角和「关于」页各写一份，改了一处忘另一处，用户看到两个版本号。
        public const string AppVersion = "1.0.8";
        public const string EditionLabel = "开源版 · MIT No Anthropic";
        public const string ReleaseRepo = "kalen2482/NoteRAG-Releases";

        // ---- 颜色（柔和现代、贴合 OneNote 2024 浅灰/纯白体系）----
        public static readonly Color Primary = Color.FromArgb(119, 25, 170);          // #7719AA
        public static readonly Color PrimaryHover = Color.FromArgb(94, 19, 135);      // #5E1387
        public static readonly Color PrimarySoft = Color.FromArgb(245, 238, 251);     // #F5EEFB
        public static readonly Color Bg = Color.FromArgb(245, 245, 248);              // #F5F5F8
        public static readonly Color Surface = Color.FromArgb(255, 255, 255);         // #FFFFFF
        public static readonly Color Line = Color.FromArgb(234, 234, 240);            // #EAEAF0
        public static readonly Color Line2 = Color.FromArgb(218, 218, 226);           // #DADAE2
        public static readonly Color Text = Color.FromArgb(36, 36, 42);               // #24242A
        public static readonly Color Text2 = Color.FromArgb(92, 92, 104);             // #5C5C68
        public static readonly Color Text3 = Color.FromArgb(148, 148, 160);           // #9494A0
        public static readonly Color Ok = Color.FromArgb(16, 124, 16);                // #107C10
        public static readonly Color OkSoft = Color.FromArgb(231, 244, 231);          // #E7F4E7
        public static readonly Color OkLine = Color.FromArgb(183, 224, 183);          // #B7E0B7
        public static readonly Color Warn = Color.FromArgb(180, 83, 9);               // #B45309
        public static readonly Color WarnSoft = Color.FromArgb(255, 244, 229);        // #FFF4E5
        public static readonly Color Danger = Color.FromArgb(196, 43, 28);            // #C42B1C
        public static readonly Color DangerSoft = Color.FromArgb(252, 235, 235);      // #FCEBEB
        public static readonly Color DangerLine = Color.FromArgb(240, 191, 191);      // #F0BFBF
        public static readonly Color UserBubbleBg = Color.FromArgb(243, 236, 250);    // #F3ECFA
        public static readonly Color UserBubbleText = Color.FromArgb(59, 18, 84);     // #3B1254
        public static readonly Color DisabledPrimary = Color.FromArgb(204, 180, 220); // #CCB4DC
        public static readonly Color NavHover = Color.FromArgb(236, 236, 242);        // #ECECF2
        public static readonly Color ChipLine = Color.FromArgb(220, 194, 238);        // #DCC2EE
        public static readonly Color ToastBg = Color.FromArgb(36, 36, 42);            // #24242A
        public static readonly Color TitleBorder = Color.FromArgb(217, 217, 224);     // #D9D9E0
        public static readonly Color Edge = Color.FromArgb(176, 176, 190);            // #B0B0BE
        public static readonly Color Dot = Color.FromArgb(172, 162, 188);             // #ACA2BC（思考中圆点）

        // ---- 字体（原型字体族 Segoe UI / Microsoft YaHei / PingFang SC，WinForms 取微软雅黑）----
        //
        // ★ 0.5.36：整条字号基线整体上调，并把层级收敛成 4 级 ★
        // 用户反馈「字体太小、大小不统一」。实测旧的一套是 8.25 / 9.75 / 10.5 / 12 / 12 / 15 —
        // 既有两个只差 0.75pt 的档位（9.75 与 10.5，肉眼分不出，只会觉得"哪里怪怪的"），
        // 又有一条掉到 8.25pt（约 11px）的极小字，用在胶囊、徽标、说明文字上 ——
        // 中文在 11px 下笔画会粘连，看着就是"糊、小、累"。
        //
        // 现在的层级只有四级，每级之间至少差 1.5pt，一眼能分出主次：
        //   ① 辅助 9.5pt  —— 说明、胶囊、徽标、表头
        //   ② 次要 10.5pt —— 表格正文、按钮、段落说明
        //   ③ 正文 11.5pt —— 普通正文、输入框、聊天气泡
        //   ④ 标题 13.5pt / 数字 17pt / 品牌 13pt
        //
        // ⚠️ 改这里必须同步检查「写死高度」的地方。这些控件的宽高不是靠字体算出来的，
        //    字号一变大就会把文字裁掉半行：StatusPill / SourceChip / 聊天气泡的动作行 /
        //    知识库页统计卡与状态徽标 / 设置页的说明行。本次改动已一并调整（见各处注释）。
        public const string FontFamily = "Microsoft YaHei";
        public static readonly Font FontBody = new Font(FontFamily, 10.25f, FontStyle.Regular);
        public static readonly Font FontBodyBold = new Font(FontFamily, 10.25f, FontStyle.Bold);
        public static readonly Font FontSecondary = new Font(FontFamily, 9.5f, FontStyle.Regular);
        public static readonly Font FontSecondaryBold = new Font(FontFamily, 9.5f, FontStyle.Bold);
        public static readonly Font FontSmall = new Font(FontFamily, 8.75f, FontStyle.Regular);
        public static readonly Font FontSmallBold = new Font(FontFamily, 8.75f, FontStyle.Bold);
        public static readonly Font FontTitle = new Font(FontFamily, 11.5f, FontStyle.Bold);
        public static readonly Font FontH2 = new Font(FontFamily, 12.5f, FontStyle.Bold);
        public static readonly Font FontBig = new Font(FontFamily, 14.5f, FontStyle.Bold);

        public static readonly Font FontInput = new Font(FontFamily, 10.5f, FontStyle.Regular);

        public static Font NativePt(double pt, FontStyle style)
        {
            int px = S(pt * 96.0 / 72.0);
            if (px < 8) px = 8;
            return new Font(FontFamily, px, style, GraphicsUnit.Pixel);
        }

        public static Font NativeMono(double pt, FontStyle style)
        {
            int px = S(pt * 96.0 / 72.0);
            if (px < 8) px = 8;
            return new Font(FontMonoFamily, px, style, GraphicsUnit.Pixel);
        }

        public const string FontMonoFamily = "Consolas";
        public static readonly Font FontCode = new Font(FontMonoFamily, 9.5f, FontStyle.Regular);

        public static readonly Font FontMdH1 = new Font(FontFamily, 13.5f, FontStyle.Bold);
        public static readonly Font FontMdH2 = new Font(FontFamily, 12f, FontStyle.Bold);
        public static readonly Font FontMdH3 = new Font(FontFamily, 10.75f, FontStyle.Bold);

        // ---- 尺寸 ----
        public const int Radius = 8;      // 圆角 r = 8px
        public const int CardRadius = 10; // 卡片/窗口 10px

        // ---- ★ DPI 缩放（v0.5.10）★ ----
        //
        // 背景：程序原先没有声明 DPI 感知，在 150% 缩放的屏幕上被 Windows 把整张 900x620 的画面
        // **位图放大 1.5 倍**再贴屏，于是文字、图标、边线、圆角一起发虚（不是字体问题，换字体无效）。
        //
        // 现在改成：启动时声明"系统 DPI 感知"（见 Program.Main），Windows 不再替我们缩放，
        // 由我们**自己按比例画**。代价是：界面里每一处"以像素写死的尺寸"都必须先乘 Scale，
        // 否则 150% 屏上会得到一个"字很大、框很小"的错位界面。
        //
        // 为什么字体不用乘：字体用"磅(pt)"声明，GDI+ 会按屏幕实际 DPI 自动换算
        // （144 DPI 下 10.5pt 自然画成 1.5 倍大小）。所以本次改动的全部内容就是：
        // **把像素常量改写成 Theme.S(原值)、把 Bounds 改写成 Theme.Rect(...)**。
        //
        // 声明的是"系统 DPI 感知"，即以主显示器为准。把窗口拖到 DPI 不同的另一台显示器上时，
        // 系统会退回"整张缩放"的老办法（即改之前那个略虚的效果）—— 优雅降级，不会错位。
        public static float Scale = 1f;

        /// <summary>把"设计像素"换算成当前 DPI 下的物理像素。界面里所有尺寸常量都要过这里。</summary>
        public static int S(double design) { return (int)Math.Round(design * Scale); }

        public static Size Sz(double w, double h) { return new Size(S(w), S(h)); }
        public static Point Pt(double x, double y) { return new Point(S(x), S(y)); }
        public static Rectangle Rect(double x, double y, double w, double h)
        {
            return new Rectangle(S(x), S(y), S(w), S(h));
        }

        /// <summary>圆角半径（已按 DPI 换算）。画圆角路径要用这个，不要直接用 Radius 常量。</summary>
        public static int RadiusPx { get { return S(Radius); } }
        public static int CardRadiusPx { get { return S(CardRadius); } }

        /// <summary>1px 线宽（已按 DPI 换算，作为 float 保留 1.5 这种小数）。</summary>
        public static float LineW { get { return 1f * Scale; } }

        /// <summary>任意线宽换算：Lw(1.5) = 1.5 物理像素 * Scale。描边一律走这里。</summary>
        public static float Lw(double design) { return (float)(design * Scale); }
    }
}
