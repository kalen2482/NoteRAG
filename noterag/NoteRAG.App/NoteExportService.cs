using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;

namespace NoteRAG.App
{
    public class NoteExportResult
    {
        public bool Attempted;      // 是否真的找到了导出脚本并尝试执行
        public bool Ok;
        public int ExitCode = -1;
        public string Message = ""; // 一句话给人看
        public string Output = "";  // 脚本原始输出（只保留尾部，用于排查）

        public static NoteExportResult Skip(string why)
        {
            NoteExportResult r = new NoteExportResult();
            r.Attempted = false;
            r.Message = why;
            return r;
        }
    }

    /// <summary>
    /// 调用随包分发的 OneNote 导出脚本，把 OneNote 的 .one 备份转成 Markdown 副本。
    ///
    /// 为什么必须有这一环：NoteRAG 索引的是 Markdown 副本，不是活的 OneNote。
    /// 如果只做"索引"不做"导出"，用户新写的笔记永远进不来，界面上却一切正常
    /// （"一键索引"成功、页数没变）—— 这种沉默失效比比皆是。
    /// 所以"一键索引"的真实含义应当是「导出 + 索引」，两件事一起做。
    ///
    /// 脚本随安装包分发在 &lt;安装根&gt;\graph\export-notes.ps1，由 graph\interop\export_one.exe 完成 .one → md。
    /// 找不到脚本时不报错、不阻断索引，只是明确告诉用户"这次用的是已有副本"。
    /// </summary>
    public static class NoteExportService
    {
        private const int TimeoutMs = 600000;   // 10 分钟：笔记多时 .one 解析会慢

        /// <summary>在常见布局里找导出脚本；找不到返回 null。</summary>
        public static string FindScript()
        {
            List<string> roots = new List<string>();
            try
            {
                string discovered = PathResolver.DiscoverRoot();
                if (!string.IsNullOrEmpty(discovered)) roots.Add(discovered);
            }
            catch { }

            try
            {
                string exeDir = Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath);
                if (!string.IsNullOrEmpty(exeDir))
                {
                    roots.Add(Path.GetFullPath(Path.Combine(exeDir, "..\\..")));   // 安装布局：<根>\noterag\NoteRAG.App
                    roots.Add(Path.GetFullPath(Path.Combine(exeDir, "..")));
                    roots.Add(exeDir);
                }
            }
            catch { }

            for (int i = 0; i < roots.Count; i++)
            {
                try
                {
                    string p = Path.Combine(Path.Combine(roots[i], "graph"), "export-notes.ps1");
                    if (File.Exists(p)) return p;
                }
                catch { }
            }
            return null;
        }

        /// <summary>
        /// 执行导出：优先通过 OneNote 桌面版 COM 实时直读（刚写完的笔记立刻同步，且保留稳定 PageId）；
        /// 若 OneNote 未运行或实时直读失败，自动回退到备份目录导出脚本（graph\export-notes.ps1）。
        /// 绝不抛异常：任何失败都折算成 result.Ok=false + 一句人话。
        /// </summary>
        public static NoteExportResult Run(string outDir, Action<string> onLine, CancellationToken cancel)
        {
            // 1) 优先尝试 OneNote 实时直读
            try
            {
                OneNotePageMap pageMap = new OneNotePageMap();
                OneNoteDirectExportResult direct = OneNoteComService.ExportAllPages(outDir, pageMap, onLine, cancel);
                if (cancel.IsCancellationRequested)
                {
                    return new NoteExportResult { Attempted = true, Ok = false, Message = "已取消同步" };
                }
                if (direct.Attempted && direct.Ok)
                {
                    return new NoteExportResult
                    {
                        Attempted = true,
                        Ok = true,
                        ExitCode = 0,
                        Message = direct.Message
                    };
                }
                if (direct.Attempted && !direct.Ok && onLine != null)
                {
                    onLine("实时直读未完成（" + direct.Message + "），尝试使用 OneNote 备份目录导出…");
                }
            }
            catch { }

            // 2) 回退：OneNote 备份文件导出脚本
            string script = FindScript();
            if (string.IsNullOrEmpty(script))
                return NoteExportResult.Skip("OneNote 未运行且未找到备份导出脚本（graph\\export-notes.ps1），本次只索引已有副本。");

            NoteExportResult r = new NoteExportResult();
            r.Attempted = true;

            try
            {
                ProcessStartInfo psi = new ProcessStartInfo("powershell.exe");
                psi.Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File \"" + script + "\"";
                if (!string.IsNullOrEmpty(outDir))
                    psi.Arguments += " -OutDir \"" + outDir + "\"";
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = Encoding.UTF8;
                psi.StandardErrorEncoding = Encoding.UTF8;
                psi.WorkingDirectory = Path.GetDirectoryName(script);

                using (Process p = new Process())
                {
                    p.StartInfo = psi;
                    StringBuilder log = new StringBuilder();
                    p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data == null) return;
                        log.AppendLine(e.Data);
                        if (onLine != null) onLine(e.Data);
                    };
                    p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data == null) return;
                        log.AppendLine(e.Data);
                    };
                    p.Start();
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();

                    Stopwatch sw = Stopwatch.StartNew();
                    while (!p.WaitForExit(200))
                    {
                        if (cancel.IsCancellationRequested)
                        {
                            try { if (!p.HasExited) p.Kill(); } catch { }
                            r.Message = "已取消导出";
                            return r;
                        }
                        if (sw.ElapsedMilliseconds > TimeoutMs)
                        {
                            try { if (!p.HasExited) p.Kill(); } catch { }
                            r.ExitCode = -2;
                            r.Message = "导出超时（超过 " + (TimeoutMs / 60000) + " 分钟），本次只索引已有副本。";
                            r.Output = Tail(log.ToString());
                            return r;
                        }
                    }
                    r.ExitCode = p.ExitCode;
                    r.Output = Tail(log.ToString());
                }
            }
            catch (Exception ex)
            {
                r.Message = "导出未能执行：" + ex.Message;
                return r;
            }

            r.Ok = r.ExitCode == 0;
            if (r.Ok) r.Message = "已从 OneNote 导出笔记副本";
            else if (r.ExitCode == 2) r.Message = "导出失败：安装不完整（缺少 graph\\interop\\export_one.exe），本次只索引已有副本。";
            else if (r.ExitCode == 3) r.Message = "导出失败：没找到 OneNote 备份目录。请在 OneNote 里开启「自动备份我的笔记本」后重试；本次只索引已有副本。";
            else r.Message = "导出失败（退出码 " + r.ExitCode + "），本次只索引已有副本。";
            return r;
        }

        private static string Tail(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            text = text.TrimEnd();
            int max = 2000;
            return text.Length <= max ? text : text.Substring(text.Length - max);
        }
    }
}
