using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using NoteRAG.App;
using NoteRAG.App.Ui;

namespace NoteRAG.Connect
{
    /// <summary>
    /// NoteRAG v1.0 OneNote 桌面版原生增强加载项：
    ///   1. 注入充实美观的 4 大功能组（AI 笔记助手 / Markdown 原生支持 / Notion 快捷组件 / 整理与系统）
    ///   2. 直接持有 OneNote OnConnection 传入的活 Application 实例（通过 IGlobalInterfaceTable 跨套间安全共享），
    ///      彻底解决外部进程 CoCreateInstance 偶发 CO_E_SERVER_EXEC_FAILURE 的顽疾
    ///   3. 在会话内托管前台局部热键（Enter 实时转原生 Markdown、Ctrl+Shift+V/M/C）与本地高速命名管道桥接
    /// </summary>
    [ComVisible(true)]
    [Guid("B3C7A11E-4D2F-4B8A-9C5E-1F6A7B8C9D0E")]
    [ProgId("NoteRAG.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private const string RibbonXml =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"" +
            "           onLoad=\"OnRibbonLoad\" loadImage=\"LoadRibbonImage\">" +
            "  <ribbon>" +
            "    <tabs>" +
            "      <tab id=\"NoteRAGTab\" label=\"NoteRAG\">" +
            // ---- 分组 1：AI 笔记助手 ----
            "        <group id=\"GrpAi\" label=\"AI 笔记助手\">" +
            "          <button id=\"OpenNoteRAG\" label=\"AI 面板\" size=\"large\"" +
            "                  image=\"noterag-open.png\" onAction=\"OnOpenPanel\"" +
            "                  screentip=\"打开 NoteRAG AI 侧边栏\"" +
            "                  supertip=\"在 OneNote 右侧无缝展开现代 AI 助手面板，向全部笔记提问或一键写回内容。\" />" +
            "          <button id=\"BtnAiSummary\" label=\"总结本页\" size=\"large\"" +
            "                  image=\"rib-ai-summary.png\" onAction=\"OnAiSummary\"" +
            "                  screentip=\"AI 总结当前页面\"" +
            "                  supertip=\"自动读取当前正在浏览的 OneNote 页面，提炼结构化核心结论与要点。\" />" +
            "          <button id=\"BtnAiTodo\" label=\"提取待办\" size=\"large\"" +
            "                  image=\"rib-ai-todo.png\" onAction=\"OnAiTodo\"" +
            "                  screentip=\"AI 提取待办事项\"" +
            "                  supertip=\"从当前笔记正文中自动梳理行动项、负责人与关键节点。\" />" +
            "          <button id=\"BtnAiPolish\" label=\"AI 润色\" size=\"large\"" +
            "                  image=\"rib-ai-polish.png\" onAction=\"OnAiPolish\"" +
            "                  screentip=\"AI 润色与结构化排版\"" +
            "                  supertip=\"将选中的零散记录或整页草稿润色为条理清晰的 Markdown 笔记，支持一键插回。\" />" +
            "        </group>" +
            // ---- 分组 2：Markdown 原生支持 ----
            "        <group id=\"GrpMd\" label=\"Markdown 支持\">" +
            "          <toggleButton id=\"ToggleLiveMd\" size=\"large\"" +
            "                        image=\"rib-md-live.png\"" +
            "                        getLabel=\"GetLiveMdLabel\" getPressed=\"GetLiveMdPressed\"" +
            "                        onAction=\"OnToggleLiveMd\"" +
            "                        screentip=\"回车实时转换 Markdown\"" +
            "                        supertip=\"开启后，在 OneNote 正文中输入 # 标题、- 列表、- [ ] 待办、==高亮==、> [!INFO]、[TOC]、$$公式$$ 等语法按回车自动变原生排版。\" />" +
            "          <menu id=\"MenuMdFormat\" label=\"格式\" size=\"large\" itemSize=\"normal\"" +
            "                image=\"rib-md-convert.png\"" +
            "                screentip=\"一键应用 Markdown 格式（参考 MarkDesk）\"" +
            "                supertip=\"对当前行或选中段落一键套用 H1-H3 标题、高亮、行内代码、删除线、引用、待办复选框、列表或分割线。\">" +
            "            <button id=\"FmtH1\"     label=\"H1 一级标题 (# )\"       onAction=\"OnFmtH1\" />" +
            "            <button id=\"FmtH2\"     label=\"H2 二级标题 (## )\"      onAction=\"OnFmtH2\" />" +
            "            <button id=\"FmtH3\"     label=\"H3 三级标题 (### )\"     onAction=\"OnFmtH3\" />" +
            "            <menuSeparator id=\"SepFmt1\" />" +
            "            <button id=\"FmtHl\"     label=\"高亮标记 (==高亮==)\"     onAction=\"OnFmtHighlight\" />" +
            "            <button id=\"FmtCode\"   label=\"行内代码 (`code`)\"       onAction=\"OnFmtInlineCode\" />" +
            "            <button id=\"FmtStrike\" label=\"删除线 (~~文本~~)\"       onAction=\"OnFmtStrike\" />" +
            "            <button id=\"FmtQuote\"  label=\"引用卡片 (> 引用)\"       onAction=\"OnFmtQuote\" />" +
            "            <menuSeparator id=\"SepFmt2\" />" +
            "            <button id=\"FmtTodo\"   label=\"待办复选框 (- [ ])\"      onAction=\"OnFmtTodo\" />" +
            "            <button id=\"FmtBullet\" label=\"无序列表 (- 项目)\"       onAction=\"OnFmtBullet\" />" +
            "            <button id=\"FmtNum\"    label=\"有序列表 (1. 项目)\"      onAction=\"OnFmtNumbered\" />" +
            "            <button id=\"FmtHr\"     label=\"插入分割线 (---)\"        onAction=\"OnInsertDivider\" />" +
            "          </menu>" +
            "          <button id=\"BtnPasteMd\" label=\"粘贴 MD\" size=\"large\"" +
            "                  image=\"rib-md-paste.png\" onAction=\"OnPasteMd\"" +
            "                  screentip=\"粘贴剪贴板 Markdown 为原生排版 (Ctrl+Shift+V)\"" +
            "                  supertip=\"把从网页、大模型或文档复制的 Markdown 直接以 OneNote 原生标题、紫底表头表格、高亮代码框与复选框粘贴到光标位置。\" />" +
            "          <button id=\"BtnConvertMd\" label=\"选区转换\" size=\"large\"" +
            "                  image=\"rib-md-convert.png\" onAction=\"OnConvertMd\"" +
            "                  screentip=\"将选中 Markdown 原文转为原生排版 (Ctrl+Shift+M)\"" +
            "                  supertip=\"选中页面中已有的原始 Markdown 段落，一键原地渲染为 OneNote 原生标题、列表、表格和代码框。\" />" +
            "          <button id=\"BtnCopyMd\" label=\"复制 MD\" size=\"large\"" +
            "                  image=\"rib-md-copy.png\" onAction=\"OnCopyMd\"" +
            "                  screentip=\"将当前页复制为干净 Markdown (Ctrl+Shift+C)\"" +
            "                  supertip=\"把当前 OneNote 页面（含标题、表格、复选框、列表）反向导出为标准 Markdown 文本放入剪贴板。\" />" +
            "        </group>" +
            // ---- 分组 3：Notion / MarkDesk 快捷组件 ----
            "        <group id=\"GrpBlocks\" label=\"快捷组件\">" +
            "          <menu id=\"MenuCodeBox\" label=\"代码/公式\" size=\"large\" itemSize=\"normal\"" +
            "                image=\"rib-blk-code.png\"" +
            "                screentip=\"插入多语言代码框、公式块或 Mermaid 流程图\"" +
            "                supertip=\"在光标位置插入带语言标签与语法高亮的代码框，或数学公式卡片与 Mermaid 流程图模板。\">" +
            "            <button id=\"CodePy\"      label=\"Python 代码框\"           onAction=\"OnInsertCodePy\" />" +
            "            <button id=\"CodeSql\"     label=\"SQL 查询代码框\"          onAction=\"OnInsertCodeSql\" />" +
            "            <button id=\"CodeJs\"      label=\"JavaScript / TS 代码框\" onAction=\"OnInsertCodeJs\" />" +
            "            <button id=\"CodeCs\"      label=\"C# / Java 代码框\"        onAction=\"OnInsertCodeCs\" />" +
            "            <button id=\"CodeBash\"    label=\"Shell / PowerShell 框\"   onAction=\"OnInsertCodeBash\" />" +
            "            <button id=\"CodeJson\"    label=\"JSON 配置代码框\"         onAction=\"OnInsertCodeJson\" />" +
            "            <menuSeparator id=\"SepCode1\" />" +
            "            <button id=\"BlkFormula\"  label=\"∑ 数学公式块 ($$...$$)\"  onAction=\"OnInsertFormula\" />" +
            "            <button id=\"BlkMermaid\"  label=\"Mermaid 流程图模板\"      onAction=\"OnInsertMermaid\" />" +
            "          </menu>" +
            "          <menu id=\"MenuCallout\" label=\"提示块\" size=\"large\" itemSize=\"normal\"" +
            "                image=\"rib-blk-info.png\"" +
            "                screentip=\"插入 5 种 MarkDesk / Notion 风格彩色提示块\"" +
            "                supertip=\"在光标后插入蓝色信息、绿色技巧、琥珀警告、红色风险或紫色引用提示卡片。\">" +
            "            <button id=\"CalloutInfo\"    label=\"💡 信息提示框 (Info / Note)\" onAction=\"OnInsertInfoBox\" />" +
            "            <button id=\"CalloutSuccess\" label=\"✅ 成功 / 技巧框 (Tip)\"      onAction=\"OnInsertSuccessBox\" />" +
            "            <button id=\"CalloutWarn\"    label=\"⚠️ 警告提示框 (Warning)\"     onAction=\"OnInsertWarnBox\" />" +
            "            <button id=\"CalloutDanger\"  label=\"❗ 危险 / 重点框 (Danger)\"   onAction=\"OnInsertDangerBox\" />" +
            "            <button id=\"CalloutQuote\"   label=\"💬 引用卡片 (Quote)\"         onAction=\"OnInsertQuoteBox\" />" +
            "          </menu>" +
            "          <menu id=\"MenuTable\" label=\"插表格\" size=\"large\" itemSize=\"normal\"" +
            "                image=\"rib-blk-table.png\"" +
            "                screentip=\"插入紫底表头原生表格\"" +
            "                supertip=\"按常用场景一键插入 3×3 标准表、双列清单表或 4×4 方案对比表。\">" +
            "            <button id=\"Tbl3x3\" label=\"3 × 3 标准模块表\" onAction=\"OnInsertTable\" />" +
            "            <button id=\"Tbl2x4\" label=\"2 × 4 双列清单表\" onAction=\"OnInsertTable2x4\" />" +
            "            <button id=\"Tbl4x4\" label=\"4 × 4 方案对比表\" onAction=\"OnInsertTable4x4\" />" +
            "          </menu>" +
            "          <button id=\"BtnInsertToc\" label=\"插目录\" size=\"large\"" +
            "                  image=\"rib-blk-toc.png\" onAction=\"OnInsertToc\"" +
            "                  screentip=\"自动生成可跳转的页面目录 ([TOC])\"" +
            "                  supertip=\"自动扫描本页所有标题段落，在页面顶部生成带超链接跳转的 Notion 风格目录卡片。\" />" +
            "        </group>" +
            // ---- 分组 4：整理与系统 ----
            "        <group id=\"GrpSys\" label=\"整理与系统\">" +
            "          <button id=\"BtnMergeLines\" label=\"合并断行\" size=\"large\"" +
            "                  image=\"rib-sys-merge.png\" onAction=\"OnMergeLines\"" +
            "                  screentip=\"智能合并选中文字的多余断行\"" +
            "                  supertip=\"将从 PDF、网页或聊天记录粘贴过来的碎断行智能连成完整自然段（中文无缝连接，英文自动留空格）。\" />" +
            "          <button id=\"IndexNoteRAG\" label=\"同步笔记\" size=\"large\"" +
            "                  image=\"noterag-index.png\" onAction=\"OnIndex\"" +
            "                  screentip=\"增量同步 OneNote 笔记到本地知识库\"" +
            "                  supertip=\"实时读取最新变更的笔记页面并更新本地向量索引，未改动笔记自动秒级跳过。\" />" +
            "          <button id=\"SettingsNoteRAG\" label=\"设置\" size=\"large\"" +
            "                  image=\"noterag-settings.png\" onAction=\"OnSettings\"" +
            "                  screentip=\"NoteRAG 系统设置\"" +
            "                  supertip=\"配置大模型密钥、本地 BGE/Qwen3 离线向量模型与 Markdown 偏好。\" />" +
            "        </group>" +
            "      </tab>" +
            "    </tabs>" +
            "  </ribbon>" +
            "</customUI>";

        private IRibbonUI _ribbon;
        private OneNoteBridgeServer _bridgeServer;
        private Thread _uiThread;
        private ApplicationContext _uiCtx;
        private Control _uiInvoker;
        private OneNoteHudToast _hud;
        private OneNoteHotkeyService _hotkeys;
        private volatile bool _liveMdEnabled = true;
        private volatile bool _hotkeysEnabled = true;

        private static readonly Dictionary<string, string> ImageResourceMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "noterag-open.png",     "NoteRAG.Ribbon.Open.png" },
            { "noterag-index.png",    "NoteRAG.Ribbon.Index.png" },
            { "noterag-settings.png", "NoteRAG.Ribbon.Settings.png" },
            { "rib-ai-summary.png",   "NoteRAG.Ribbon.AiSummary.png" },
            { "rib-ai-todo.png",      "NoteRAG.Ribbon.AiTodo.png" },
            { "rib-ai-polish.png",    "NoteRAG.Ribbon.AiPolish.png" },
            { "rib-md-live.png",      "NoteRAG.Ribbon.MdLive.png" },
            { "rib-md-paste.png",     "NoteRAG.Ribbon.MdPaste.png" },
            { "rib-md-convert.png",   "NoteRAG.Ribbon.MdConvert.png" },
            { "rib-md-copy.png",      "NoteRAG.Ribbon.MdCopy.png" },
            { "rib-blk-code.png",     "NoteRAG.Ribbon.BlkCode.png" },
            { "rib-blk-info.png",     "NoteRAG.Ribbon.BlkInfo.png" },
            { "rib-blk-warn.png",     "NoteRAG.Ribbon.BlkWarn.png" },
            { "rib-blk-table.png",    "NoteRAG.Ribbon.BlkTable.png" },
            { "rib-blk-toc.png",      "NoteRAG.Ribbon.BlkToc.png" },
            { "rib-sys-merge.png",    "NoteRAG.Ribbon.SysMerge.png" }
        };

        private static void Log(string msg)
        {
            try
            {
                string p = Path.Combine(Path.GetTempPath(), "NoteRAG-connect.log");
                File.AppendAllText(p, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + "\r\n");
            }
            catch { }
        }

        #region IDTExtensibility2
        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            Log("OnConnection v1.0.2 connectMode=" + connectMode);
            try
            {
                // 不缓存 OnConnection 传入的 application：
                // 1) 该 RCW 在 64 位 OneNote 上无法强转为 Microsoft.Office.Interop.OneNote.Application；
                // 2) 持有该引用会阻止 OneNote 正常退出，触发“正在清理上次打开之后的内容”。
                // 与 OneMore 一致，所有 COM 调用均按需 new Microsoft.Office.Interop.OneNote.Application() 并在用完后立即释放。
                ReloadMarkdownSettings();
            }
            catch (Exception ex) { Log("OnConnection init err: " + ex.Message); }
        }

        public void OnStartupComplete(ref Array custom)
        {
            Log("OnStartupComplete v1.0.8");
            StartBackgroundServices();
            // 若用户启用了“随 OneNote 自动启动与关闭”，延迟 1.5s 无感拉起 NoteRAG（避免阻塞 OneNote 自身冷启动）
            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    Thread.Sleep(1500);
                    AppSettings s = new SettingsStore().Load();
                    if (s != null && s.AutoStartWithOneNote)
                    {
                        Process[] existing = Process.GetProcessesByName("NoteRAG");
                        bool alreadyRunning = existing != null && existing.Length > 0;
                        if (existing != null)
                            for (int i = 0; i < existing.Length; i++) try { existing[i].Dispose(); } catch { }
                        if (!alreadyRunning) Launch("");
                    }
                }
                catch (Exception ex) { Log("AutoLaunch NoteRAG err: " + ex.Message); }
            });
        }

        public void OnAddInsUpdate(ref Array custom)
        {
            Log("OnAddInsUpdate");
        }

        public void OnBeginShutdown(ref Array custom)
        {
            Log("OnBeginShutdown");
            StopBackgroundServices();
            ComGitHolder.Revoke();
            ReleaseRibbonAndGc();
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            Log("OnDisconnection removeMode=" + removeMode);
            StopBackgroundServices();
            ComGitHolder.Revoke();
            ReleaseRibbonAndGc();
        }

        private void ReleaseRibbonAndGc()
        {
            try
            {
                if (_ribbon != null && Marshal.IsComObject(_ribbon))
                    Marshal.FinalReleaseComObject(_ribbon);
                _ribbon = null;
            }
            catch { }
            try
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            catch { }
        }
        #endregion

        private void StartBackgroundServices()
        {
            try
            {
                if (_bridgeServer == null)
                {
                    _bridgeServer = new OneNoteBridgeServer(delegate
                    {
                        ReloadMarkdownSettings();
                        InvalidateLiveToggle();
                    });
                    _bridgeServer.Start();
                }

                if (_uiThread == null)
                {
                    _uiThread = new Thread(delegate()
                    {
                        try
                        {
                            _uiInvoker = new Control();
                            _uiInvoker.CreateControl();
                            _hud = new OneNoteHudToast();
                            _hotkeys = new OneNoteHotkeyService(
                                delegate(string msg) { ShowHud(msg); },
                                null);
                            _hotkeys.Configure(_hotkeysEnabled, _liveMdEnabled);
                            _uiCtx = new ApplicationContext();
                            Application.Run(_uiCtx);
                        }
                        catch (Exception ex) { Log("UI/Hotkey STA thread err: " + ex.Message); }
                    });
                    _uiThread.SetApartmentState(ApartmentState.STA);
                    _uiThread.IsBackground = true;
                    _uiThread.Name = "NoteRAG_Connect_STA";
                    _uiThread.Start();
                }
            }
            catch (Exception ex) { Log("StartBackgroundServices err: " + ex.Message); }
        }

        private void StopBackgroundServices()
        {
            try
            {
                if (_bridgeServer != null) { _bridgeServer.Dispose(); _bridgeServer = null; }
                if (_uiInvoker != null && _uiInvoker.IsHandleCreated)
                {
                    try
                    {
                        _uiInvoker.Invoke((Action)delegate
                        {
                            if (_hotkeys != null) { _hotkeys.Dispose(); _hotkeys = null; }
                            if (_hud != null) { _hud.Dispose(); _hud = null; }
                            if (_uiCtx != null) _uiCtx.ExitThread();
                        });
                    }
                    catch { }
                }
                if (_uiThread != null)
                {
                    try { _uiThread.Join(600); } catch { }
                    _uiThread = null;
                }
                _uiInvoker = null;
                _uiCtx = null;
            }
            catch { }
        }

        private void ReloadMarkdownSettings()
        {
            try
            {
                AppSettings s = new SettingsStore().Load();
                _hotkeysEnabled = s.EnableMarkdownHotkeys;
                _liveMdEnabled = s.EnableLiveMarkdown;
                if (_uiInvoker != null && _uiInvoker.IsHandleCreated)
                {
                    _uiInvoker.BeginInvoke((Action)delegate
                    {
                        if (_hotkeys != null) _hotkeys.Configure(_hotkeysEnabled, _liveMdEnabled);
                    });
                }
            }
            catch { }
        }

        private void ShowHud(string msg)
        {
            if (string.IsNullOrEmpty(msg)) return;
            try
            {
                if (_uiInvoker != null && _uiInvoker.IsHandleCreated)
                {
                    _uiInvoker.BeginInvoke((Action)delegate
                    {
                        if (_hud != null && !_hud.IsDisposed) _hud.ShowHud(msg);
                    });
                }
            }
            catch { }
        }

        private void InvalidateLiveToggle()
        {
            try { if (_ribbon != null) _ribbon.InvalidateControl("ToggleLiveMd"); }
            catch { }
        }

        #region IRibbonExtensibility & 图标回调
        public string GetCustomUI(string RibbonID)
        {
            Log("GetCustomUI RibbonID=\"" + RibbonID + "\" -> " + RibbonXml.Length + " chars");
            return RibbonXml;
        }

        public void OnRibbonLoad(IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
            Log("OnRibbonLoad OK");
        }

        public string GetLiveMdLabel(IRibbonControl control)
        {
            return _liveMdEnabled ? "实时 MD" : "MD 已关";
        }

        public bool GetLiveMdPressed(IRibbonControl control)
        {
            return _liveMdEnabled;
        }

        public IStream LoadRibbonImage(string imageName)
        {
            try
            {
                byte[] png = RibbonImageBytes(imageName);
                if (png == null)
                {
                    Log("LoadRibbonImage missing name=" + imageName);
                    return null;
                }
                return new PngIStream(png);
            }
            catch (Exception ex)
            {
                Log("LoadRibbonImage err name=" + imageName + " " + ex.Message);
                return null;
            }
        }

        private static byte[] RibbonImageBytes(string imageName)
        {
            if (string.IsNullOrEmpty(imageName)) return null;
            string res;
            if (!ImageResourceMap.TryGetValue(imageName, out res)) return null;

            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream(res))
            {
                if (s == null) return null;
                byte[] buf = new byte[s.Length];
                int off = 0;
                while (off < buf.Length)
                {
                    int n = s.Read(buf, off, buf.Length - off);
                    if (n <= 0) break;
                    off += n;
                }
                return buf;
            }
        }
        #endregion

        #region 分组 1：AI 笔记助手回调
        public void OnOpenPanel(IRibbonControl control)
        {
            Launch("");
        }

        public void OnAiSummary(IRibbonControl control)
        {
            DispatchAiPageTask("summary");
        }

        public void OnAiTodo(IRibbonControl control)
        {
            DispatchAiPageTask("todo");
        }

        public void OnAiPolish(IRibbonControl control)
        {
            DispatchAiPageTask("polish");
        }

        private void DispatchAiPageTask(string kind)
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    string title = "当前笔记";
                    string content = "";
                    if (kind == "polish")
                    {
                        SelectionContext sel = OneNoteSelectionEditor.ReadSelectionContext();
                        if (sel.Ok && !string.IsNullOrWhiteSpace(sel.SelectedRawText) && !sel.IsSingleCursor)
                            content = sel.SelectedRawText;
                    }
                    OneNoteCurrentPage pg = OneNoteComService.GetCurrentPageLocal();
                    if (pg.Ok)
                    {
                        if (!string.IsNullOrEmpty(pg.Title)) title = pg.Title;
                        if (string.IsNullOrWhiteSpace(content)) content = pg.Markdown ?? "";
                    }
                    if (string.IsNullOrWhiteSpace(content))
                    {
                        ShowHud("当前 OneNote 页面正文为空，请先输入内容");
                        return;
                    }
                    OneNoteBridge.WriteRibbonTask(new RibbonAiTaskPayload
                    {
                        TaskKind = kind,
                        Title = title,
                        Content = content,
                        CreatedTicks = DateTime.UtcNow.Ticks
                    });
                    ShowHud(kind == "todo" ? "☑️ 正在提取待办事项…" : (kind == "polish" ? "🪄 正在唤起 AI 润色…" : "✨ 正在唤起 AI 总结本页…"));
                    Launch("--ai-task");
                }
                catch (Exception ex)
                {
                    Log("DispatchAiPageTask err: " + ex.Message);
                    Launch("");
                }
            });
        }
        #endregion

        #region 分组 2：Markdown 原生支持回调
        public void OnToggleLiveMd(IRibbonControl control, bool pressed)
        {
            _liveMdEnabled = pressed;
            try
            {
                SettingsStore store = new SettingsStore();
                AppSettings s = store.Load();
                s.EnableLiveMarkdown = pressed;
                if (pressed) s.EnableMarkdownHotkeys = true;
                _hotkeysEnabled = s.EnableMarkdownHotkeys;
                store.Save(s);
            }
            catch { }

            if (_uiInvoker != null && _uiInvoker.IsHandleCreated)
            {
                try
                {
                    _uiInvoker.BeginInvoke((Action)delegate
                    {
                        if (_hotkeys != null) _hotkeys.Configure(_hotkeysEnabled, _liveMdEnabled);
                    });
                }
                catch { }
            }
            InvalidateLiveToggle();
            ShowHud(pressed
                ? "🟢 已开启实时 Markdown：敲 # 标题 / - [ ] 待办 / > 提示 按回车自动变排版"
                : "⚪ 已暂停回车实时 Markdown 转换");
        }

        public void OnPasteMd(IRibbonControl control)
        {
            RunStaAction(delegate
            {
                string clip = "";
                try { if (Clipboard.ContainsText()) clip = Clipboard.GetText(); } catch { }
                return LiveMarkdownEngine.PasteMarkdownAtCursor(clip);
            });
        }

        public void OnConvertMd(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.ConvertSelectionOrPage(); });
        }

        public void OnCopyMd(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.CopyCurrentPageAsMarkdown(); });
        }
        #endregion

        #region 分组 2b：MarkDesk 快捷格式化回调
        public void OnFmtH1(IRibbonControl control)         { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("h1"); }); }
        public void OnFmtH2(IRibbonControl control)         { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("h2"); }); }
        public void OnFmtH3(IRibbonControl control)         { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("h3"); }); }
        public void OnFmtHighlight(IRibbonControl control)  { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("highlight"); }); }
        public void OnFmtInlineCode(IRibbonControl control) { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("inline_code"); }); }
        public void OnFmtStrike(IRibbonControl control)     { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("strike"); }); }
        public void OnFmtQuote(IRibbonControl control)      { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("quote"); }); }
        public void OnFmtTodo(IRibbonControl control)       { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("todo"); }); }
        public void OnFmtBullet(IRibbonControl control)     { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("bullet"); }); }
        public void OnFmtNumbered(IRibbonControl control)   { RunStaAction(delegate { return LiveMarkdownEngine.ApplyQuickFormat("numbered"); }); }
        public void OnInsertDivider(IRibbonControl control) { RunStaAction(delegate { return LiveMarkdownEngine.InsertDividerLine(); }); }
        #endregion

        #region 分组 3：Notion / MarkDesk 快捷组件回调
        public void OnInsertCodePy(IRibbonControl control)   { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("python"); }); }
        public void OnInsertCodeSql(IRibbonControl control)  { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("sql"); }); }
        public void OnInsertCodeJs(IRibbonControl control)   { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("javascript"); }); }
        public void OnInsertCodeCs(IRibbonControl control)   { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("csharp"); }); }
        public void OnInsertCodeBash(IRibbonControl control) { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("bash"); }); }
        public void OnInsertCodeJson(IRibbonControl control) { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("json"); }); }
        public void OnInsertFormula(IRibbonControl control)  { RunStaAction(delegate { return LiveMarkdownEngine.InsertFormulaSampleBox(); }); }
        public void OnInsertMermaid(IRibbonControl control)  { RunStaAction(delegate { return LiveMarkdownEngine.InsertCodeSampleBox("mermaid"); }); }

        public void OnInsertInfoBox(IRibbonControl control)
        {
            RunStaAction(delegate
            {
                return LiveMarkdownEngine.InsertBlockAtCursor(
                    OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Info, "在此输入重点背景说明或关键结论…"), false);
            });
        }

        public void OnInsertSuccessBox(IRibbonControl control)
        {
            RunStaAction(delegate
            {
                return LiveMarkdownEngine.InsertBlockAtCursor(
                    OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Success, "在此记录最佳实践、小技巧或已完成结论…"), false);
            });
        }

        public void OnInsertWarnBox(IRibbonControl control)
        {
            RunStaAction(delegate
            {
                return LiveMarkdownEngine.InsertBlockAtCursor(
                    OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Warning, "在此记录注意事项、边界条件或风险提示…"), false);
            });
        }

        public void OnInsertDangerBox(IRibbonControl control)
        {
            RunStaAction(delegate
            {
                return LiveMarkdownEngine.InsertBlockAtCursor(
                    OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Danger, "在此标注高风险操作、禁区或关键故障排查点…"), false);
            });
        }

        public void OnInsertQuoteBox(IRibbonControl control)
        {
            RunStaAction(delegate
            {
                return LiveMarkdownEngine.InsertBlockAtCursor(
                    OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Quote, "在此摘录重要引用或核心观点…"), false);
            });
        }

        public void OnInsertTable(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.InsertStyledTablePreset(3, 3); });
        }

        public void OnInsertTable2x4(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.InsertStyledTablePreset(2, 2); });
        }

        public void OnInsertTable4x4(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.InsertStyledTablePreset(4, 4); });
        }

        public void OnInsertToc(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.InsertPageToc(); });
        }
        #endregion

        #region 分组 4：整理与系统回调
        public void OnMergeLines(IRibbonControl control)
        {
            RunStaAction(delegate { return LiveMarkdownEngine.MergeBrokenLines(); });
        }

        public void OnIndex(IRibbonControl control)
        {
            OneNoteBridge.LogNavTrace("Connect.OnIndex entry dll=" + Assembly.GetExecutingAssembly().Location);
            Log("OnIndex invoked");
            OneNoteBridge.WriteNavigationRequest("kb");
            Launch("--index");
        }

        public void OnSettings(IRibbonControl control)
        {
            OneNoteBridge.LogNavTrace("Connect.OnSettings entry dll=" + Assembly.GetExecutingAssembly().Location);
            Log("OnSettings invoked");
            OneNoteBridge.WriteNavigationRequest("settings");
            Launch("--settings");
        }
        #endregion

        private void RunStaAction(Func<MarkdownActionResult> action)
        {
            Thread t = new Thread(delegate()
            {
                try
                {
                    MarkdownActionResult res = action();
                    if (res != null && !string.IsNullOrEmpty(res.Message))
                        ShowHud(res.Message);
                }
                catch (Exception ex)
                {
                    Log("RunStaAction err: " + ex.Message);
                    ShowHud("操作未完成：" + ex.Message);
                }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.IsBackground = true;
            t.Start();
        }

        private void Launch(string args)
        {
            string baseDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            string[] candidates = new string[]
            {
                Path.GetFullPath(Path.Combine(baseDir, "..\\NoteRAG.App\\NoteRAG.exe")),
                Path.GetFullPath(Path.Combine(baseDir, "NoteRAG.exe")),
                Path.GetFullPath(Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "Programs\\NoteRAG\\noterag\\NoteRAG.App\\NoteRAG.exe")),
                Path.GetFullPath(Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                    "NoteRAG\\noterag\\NoteRAG.App\\NoteRAG.exe"))
            };

            string exe = null;
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) { exe = candidates[i]; break; }
            }

            if (exe == null)
            {
                ShowHud("未找到 NoteRAG.exe 主程序，请检查安装目录");
                return;
            }

            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = exe;
                psi.Arguments = args == null ? "" : args;
                psi.WorkingDirectory = Path.GetDirectoryName(exe);
                psi.UseShellExecute = true;
                OneNoteBridge.LogNavTrace("Connect.Launch exe=" + exe + " args=" + (args ?? ""));
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                Log("Launch EXCEPTION " + ex.Message);
                ShowHud("启动侧边栏失败：" + ex.Message);
            }
        }
    }

    [ComVisible(true)]
    public sealed class PngIStream : IStream
    {
        private readonly MemoryStream _ms;

        public PngIStream(byte[] data)
        {
            _ms = new MemoryStream(data, false);
        }

        public void Read(byte[] pv, int cb, IntPtr pcbRead)
        {
            int n = _ms.Read(pv, 0, cb);
            if (pcbRead != IntPtr.Zero) Marshal.WriteInt32(pcbRead, n);
        }

        public void Write(byte[] pv, int cb, IntPtr pcbWritten)
        {
            if (pcbWritten != IntPtr.Zero) Marshal.WriteInt32(pcbWritten, 0);
        }

        public void Seek(long dlibMove, int dwOrigin, IntPtr plibNewPosition)
        {
            long pos = _ms.Seek(dlibMove, (SeekOrigin)dwOrigin);
            if (plibNewPosition != IntPtr.Zero) Marshal.WriteInt64(plibNewPosition, pos);
        }

        public void SetSize(long libNewSize) { throw new NotSupportedException(); }
        public void CopyTo(IStream pstm, long cb, IntPtr pcbRead, IntPtr pcbWritten) { throw new NotSupportedException(); }
        public void Commit(int grfCommitFlags) { }
        public void Revert() { }
        public void LockRegion(long libOffset, long cb, int dwLockType) { }
        public void UnlockRegion(long libOffset, long cb, int dwLockType) { }

        public void Stat(out System.Runtime.InteropServices.ComTypes.STATSTG pstatstg, int grfStatFlag)
        {
            pstatstg = new System.Runtime.InteropServices.ComTypes.STATSTG();
            pstatstg.type = 2;
            pstatstg.cbSize = _ms.Length;
            pstatstg.grfMode = 0;
            pstatstg.grfLocksSupported = 0;
            pstatstg.clsid = Guid.Empty;
            pstatstg.grfStateBits = 0;
        }

        public void Clone(out IStream ppstm) { throw new NotSupportedException(); }
    }
}
