using System;
using System.Drawing;
using System.Windows.Forms;

namespace NoteRAG.App.Pages
{
    /// <summary>页面共享上下文：持有配置 / 客户端 / 引擎 / 服务 / 宿主引用。</summary>
    public class AppContext
    {
        public AppSettings Settings;
        public SettingsStore Store;
        public EngineManager Engine;
        public WeknoraClient Client;
        public IngestService Ingest;
        public StateStore State;
        public KnowledgeStats Stats;
        public SourceResolver Sources;
        public ISourceNavigator Navigator;
        public MainForm Host;
        public int NoteCount = -1;   // -1 表示尚未统计
        public string NoteCountHint = "";   // NoteCount 取不到时的原因（给对话页显示）

        public AppContext() { }
    }

    /// <summary>页面基类：OnEnter 懒刷新 + RunOnUi 统一线程入口。</summary>
    public class PageBase : UserControl
    {
        protected AppContext Ctx;

        public PageBase(AppContext ctx)
        {
            Ctx = ctx;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Surface;
            Font = Theme.FontBody;
        }

        // 进入页面时触发一次懒刷新
        public virtual void OnEnter() { }

        // 后台线程回主线程（架构 §8.4 统一入口）
        protected void RunOnUi(Action action)
        {
            if (action == null) return;
            try
            {
                // ★ 0.5.33：窗口关闭/控件释放后，BeginInvoke 会抛 InvalidOperationException。
                // 旧实现在 catch 块里又调用一次 RunOnUi（ChatPage 的异常分支），于是 catch 内二次抛出，
                // 直接逃出 Task.Run 委托 —— 用户看到的是"关窗口时闪退"。这里做静默丢弃：
                // 界面已经不在了，回填 UI 本身没有意义。
                if (IsDisposed || Disposing) return;
                if (this.InvokeRequired)
                {
                    // ★ 0.5.35：页面还"没被显示过"时是没有窗口句柄的（NavTo 之前 Visible=false）。
                    // 旧实现直接 return，等于把后台算好的结果整条扔掉：首页的统计、
                    // 知识库页的"—"之所以永远不更新，就是这个原因。
                    // 改成借主窗口的句柄回到 UI 线程，页面自己的控件照样能改。
                    if (IsHandleCreated) this.BeginInvoke(action);
                    else if (Ctx != null && Ctx.Host != null && Ctx.Host.IsHandleCreated) Ctx.Host.BeginInvoke(action);
                }
                else
                {
                    action();
                }
            }
            catch (InvalidOperationException) { }   // 含 ObjectDisposedException（它是子类）
        }

        protected void Toast(string msg)
        {
            if (Ctx != null && Ctx.Host != null) Ctx.Host.ShowToast(msg);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
        }
    }
}
