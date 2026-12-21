using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    /// <summary>本机索引服务的三种状态。</summary>
    public enum EngineState
    {
        Down = 0,       // 没在跑
        Starting = 1,   // 已拉起，还没响应健康检查
        Up = 2          // 健康检查通过
    }

    /// <summary>
    /// 标题栏的状态徽标。
    ///
    /// ★ 0.5.36 重做，起因是用户一句话：「每次启动都显示未启动，等待过程没有提示，
    ///   用户并不理解"引擎未启动"是什么意思。」三个问题一次解决：
    ///
    ///   1. **只有二态** → 加 Starting。引擎启动要 5~20 秒，这期间旧徽标仍然写"未启动"，
    ///      等于在启动过程中一直告诉用户"坏了"，他自然会去点「启动引擎」第二次。
    ///   2. **等待过程没有提示** → Starting 状态下圆点做呼吸闪烁，"还在动"本身就是提示；
    ///      文案也直说"正在启动"。
    ///   3. **"引擎"是术语** → 界面上一律改说「本机索引」。用户不需要知道引擎是什么，
    ///      他只需要知道：这个东西决定"能不能搜到我的笔记"。
    ///      更完整的解释放在知识库页/对话页的提示语里（见 KnowledgePage.SetEngineUp、
    ///      ChatPage.RefreshEmpty），那里有空间说清"它是什么、不开启会怎样"。
    ///
    /// 宽度按最长那句文案实测得出，不再写死 112px —— 写死的结果是文案一长就被裁掉。
    /// </summary>
    public class StatusPill : Control
    {
        public const string TextUp = "本机索引已就绪";
        public const string TextStarting = "正在启动本机索引…";
        public const string TextDown = "本机索引未开启";

        private EngineState _state = EngineState.Down;
        private Timer _pulse;
        private int _phase;

        public StatusPill()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Theme.FontSmall;
            Height = Theme.S(28);
            Width = MeasureForWidest();
            Cursor = Cursors.Hand;
            _pulse = new Timer();
            _pulse.Interval = 420;
            _pulse.Tick += delegate { _phase = (_phase + 1) % 2; Invalidate(); };
            UpdateText();
        }

        public EngineState State
        {
            get { return _state; }
            set
            {
                if (_state == value) return;
                _state = value;
                if (_state == EngineState.Starting) { _phase = 0; _pulse.Start(); }
                else _pulse.Stop();
                UpdateText();
                Invalidate();
            }
        }

        /// <summary>兼容旧调用点（_pill.Ok = up）。true 等价于 Up。</summary>
        public bool Ok
        {
            get { return _state == EngineState.Up; }
            set { State = value ? EngineState.Up : EngineState.Down; }
        }

        private void UpdateText()
        {
            if (_state == EngineState.Up) Text = TextUp;
            else if (_state == EngineState.Starting) Text = TextStarting;
            else Text = TextDown;
            Invalidate();
        }

        // 三种文案里最宽的那一句决定宽度，这样状态来回切的时候布局不会抖。
        private int MeasureForWidest()
        {
            int max = 0;
            string[] all = new string[] { TextUp, TextStarting, TextDown };
            for (int i = 0; i < all.Length; i++)
            {
                Size s = TextRenderer.MeasureText(all[i], Font, new Size(int.MaxValue, int.MaxValue),
                    TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                if (s.Width > max) max = s.Width;
            }
            return max + Theme.S(24) /* 圆点 + 间距 */ + Theme.S(24) /* 左右内边距 */;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Surface);

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);

            Color bg, bd, fg;
            if (_state == EngineState.Up) { bg = Theme.OkSoft; bd = Theme.OkLine; fg = Theme.Ok; }
            else if (_state == EngineState.Starting) { bg = Theme.PrimarySoft; bd = Theme.ChipLine; fg = Theme.Primary; }
            else { bg = Theme.DangerSoft; bd = Theme.DangerLine; fg = Theme.Danger; }

            using (GraphicsPath p = Shape.Pill(r))
            {
                using (SolidBrush b = new SolidBrush(bg)) g.FillPath(b, p);
                using (Pen pen = new Pen(bd, Theme.LineW)) g.DrawPath(pen, p);
            }

            // 圆点：启动过程中做呼吸闪烁（半透明 ↔ 实心）。这是"还在动，别急"的视觉提示。
            Color dot = fg;
            if (_state == EngineState.Starting)
                dot = Shape.Blend(bg, fg, _phase == 0 ? 0.35 : 1.0);
            int cy = Height / 2;
            using (SolidBrush b = new SolidBrush(dot))
                g.FillEllipse(b, Theme.S(12), cy - Theme.S(3), Theme.S(6), Theme.S(6));

            TextRenderer.DrawText(g, Text, Font,
                new Rectangle(Theme.S(24), 0, Width - Theme.S(34), Height), fg,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.NoPrefix);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _pulse != null) { _pulse.Stop(); _pulse.Dispose(); _pulse = null; }
            base.Dispose(disposing);
        }
    }
}
