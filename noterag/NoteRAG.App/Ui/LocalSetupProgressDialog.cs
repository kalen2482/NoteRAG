using System;
using System.Drawing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NoteRAG.App.Ui
{
    internal static class LocalSetupProgressDialog
    {
        internal delegate string SetupWork(LocalEmbeddingProgressHandler setupProgress,
            IngestProgressHandler indexProgress, CancellationToken cancel);

        public static string Run(IWin32Window owner, SetupWork work)
        {
            Form dlg = new Form();
            dlg.Text = "NoteRAG 向量模型与索引";
            dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
            dlg.StartPosition = FormStartPosition.CenterParent;
            dlg.ClientSize = new Size(Theme.S(520), Theme.S(254));
            dlg.MaximizeBox = false;
            dlg.MinimizeBox = true;
            dlg.ControlBox = true;
            dlg.ShowInTaskbar = true;
            dlg.BackColor = Theme.Surface;

            Label stage = new Label
            {
                Left = Theme.S(24), Top = Theme.S(20), Width = Theme.S(472), Height = Theme.S(26),
                Font = Theme.FontBodyBold, ForeColor = Theme.Text, Text = "准备开始…"
            };
            TextBox detail = new TextBox
            {
                Left = Theme.S(24), Top = Theme.S(50), Width = Theme.S(472), Height = Theme.S(92),
                Font = Theme.FontSmall, ForeColor = Theme.Text2, BackColor = Theme.Surface,
                BorderStyle = BorderStyle.None, Multiline = true, ReadOnly = true,
                ScrollBars = ScrollBars.Vertical, TabStop = false,
                Text = "准备与索引都在后台进行，不会阻塞 OneNote。"
            };
            System.Windows.Forms.ProgressBar bar = new System.Windows.Forms.ProgressBar
            {
                Left = Theme.S(24), Top = Theme.S(154), Width = Theme.S(472), Height = Theme.S(14),
                Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 25
            };
            RoundedButton cancel = new RoundedButton
            {
                Text = "取消", Primary = false,
                Bounds = new Rectangle(Theme.S(392), Theme.S(198), Theme.S(104), Theme.S(34))
            };
            dlg.Controls.Add(stage); dlg.Controls.Add(detail); dlg.Controls.Add(bar); dlg.Controls.Add(cancel);

            CancellationTokenSource cts = new CancellationTokenSource();
            bool completed = false;
            string result = null;
            dlg.FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (!completed)
                {
                    e.Cancel = true;
                    if (!cts.IsCancellationRequested)
                    {
                        cts.Cancel();
                        cancel.Enabled = false;
                        detail.Text = "正在安全停止当前步骤…";
                    }
                }
            };
            cancel.Click += delegate
            {
                if (completed) { dlg.Close(); return; }
                cts.Cancel();
                cancel.Enabled = false;
                detail.Text = "正在安全停止当前步骤…";
            };

            dlg.Shown += delegate
            {
                Task.Run(delegate
                {
                    try
                    {
                        result = work(
                            delegate(LocalEmbeddingProgress p)
                            {
                                SafeUi(dlg, delegate
                                {
                                    stage.Text = p.Message ?? p.Stage;
                                    detail.Text = p.CanCancel ? "可以取消；OneNote 可继续正常使用。" : "此步骤正在完成，请稍候；OneNote 可继续正常使用。";
                                    cancel.Enabled = p.CanCancel && !completed;
                                    SetProgress(bar, p.Percent);
                                });
                            },
                            delegate(IngestProgress p)
                            {
                                SafeUi(dlg, delegate
                                {
                                    stage.Text = p.StageText ?? "正在索引笔记…";
                                    detail.Text = string.IsNullOrEmpty(p.CurrentFile) ? "正在读取笔记并建立本地索引。" : "当前笔记：" + p.CurrentFile;
                                    cancel.Enabled = true;
                                    SetProgress(bar, p.Percent);
                                });
                            }, cts.Token);
                    }
                    catch (OperationCanceledException) { result = "操作已取消。"; }
                    catch (Exception ex)
                    {
                        string reason = ex == null ? null : ex.Message;
                        if (string.IsNullOrWhiteSpace(reason)) reason = "未知错误";
                        result = cts.IsCancellationRequested ? "操作已取消。" : "操作未完成：" + reason;
                    }
                    SafeUi(dlg, delegate
                    {
                        completed = true;
                        stage.Text = result != null && result.StartsWith("索引完成", StringComparison.Ordinal) ? "本地索引已就绪" : "流程结束";
                        detail.Text = result ?? "流程结束。";
                        bar.Style = ProgressBarStyle.Continuous;
                        bar.Value = result != null && result.StartsWith("索引完成", StringComparison.Ordinal) ? 100 : 0;
                        cancel.Text = "关闭";
                        cancel.Enabled = true;
                    });
                });
            };

            dlg.ShowDialog(owner);
            cts.Dispose();
            dlg.Dispose();
            return result;
        }

        public static void StartNonBlocking(MainForm owner, SetupWork work, Action<string, bool> onCompleted)
        {
            Form dlg = new Form();
            dlg.Text = "NoteRAG 向量模型与首次索引";
            dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
            dlg.StartPosition = FormStartPosition.CenterParent;
            dlg.ClientSize = new Size(Theme.S(520), Theme.S(254));
            dlg.MaximizeBox = false;
            dlg.MinimizeBox = true;
            dlg.ControlBox = true;
            dlg.ShowInTaskbar = true;
            dlg.BackColor = Theme.Surface;

            Label stage = new Label
            {
                Left = Theme.S(24), Top = Theme.S(20), Width = Theme.S(472), Height = Theme.S(26),
                Font = Theme.FontBodyBold, ForeColor = Theme.Text, Text = "准备开始本地索引…"
            };
            TextBox detail = new TextBox
            {
                Left = Theme.S(24), Top = Theme.S(50), Width = Theme.S(472), Height = Theme.S(92),
                Font = Theme.FontSmall, ForeColor = Theme.Text2, BackColor = Theme.Surface,
                BorderStyle = BorderStyle.None, Multiline = true, ReadOnly = true,
                ScrollBars = ScrollBars.Vertical, TabStop = false,
                Text = "正在初始化本地向量模型并同步笔记，不阻塞 OneNote 正常使用。"
            };
            System.Windows.Forms.ProgressBar bar = new System.Windows.Forms.ProgressBar
            {
                Left = Theme.S(24), Top = Theme.S(152), Width = Theme.S(472), Height = Theme.S(14),
                Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 25
            };
            Label autoHint = new Label
            {
                Left = Theme.S(24), Top = Theme.S(172), Width = Theme.S(472), Height = Theme.S(20),
                Font = Theme.FontSmall, ForeColor = Theme.Text3,
                Text = "5 秒后将自动缩小到后台继续运行，完成后弹出气泡通知…"
            };
            RoundedButton btnBackground = new RoundedButton
            {
                Text = "缩小到后台", Primary = true,
                Bounds = new Rectangle(Theme.S(268), Theme.S(202), Theme.S(116), Theme.S(34))
            };
            RoundedButton btnCancel = new RoundedButton
            {
                Text = "取消", Primary = false,
                Bounds = new Rectangle(Theme.S(392), Theme.S(202), Theme.S(104), Theme.S(34))
            };
            dlg.Controls.Add(stage);
            dlg.Controls.Add(detail);
            dlg.Controls.Add(bar);
            dlg.Controls.Add(autoHint);
            dlg.Controls.Add(btnBackground);
            dlg.Controls.Add(btnCancel);

            CancellationTokenSource cts = new CancellationTokenSource();
            bool completed = false;
            bool hiddenNoticeShown = false;
            string result = null;
            System.Windows.Forms.Timer autoHideTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            int countdown = 5;

            Action restoreDialog = delegate
            {
                if (dlg.IsDisposed) return;
                try
                {
                    dlg.ShowInTaskbar = true;
                    if (!dlg.Visible) dlg.Show(owner);
                    if (dlg.WindowState == FormWindowState.Minimized) dlg.WindowState = FormWindowState.Normal;
                    dlg.Activate();
                }
                catch { }
            };

            Action minimizeToBackground = delegate
            {
                if (dlg.IsDisposed || completed) return;
                autoHideTimer.Stop();
                dlg.ShowInTaskbar = false;
                dlg.Hide();
                if (!hiddenNoticeShown)
                {
                    hiddenNoticeShown = true;
                    autoHint.Text = "已在后台运行（完成后会弹气泡通知，点击右下角托盘图标可恢复查看）";
                    if (owner != null)
                    {
                        owner.ShowTrayBalloon(
                            "NoteRAG 正在后台建立本地索引",
                            "您可继续使用 OneNote；索引完成后将自动弹出气泡通知（点击托盘图标可随时查看进度）。",
                            ToolTipIcon.Info,
                            restoreDialog);
                    }
                }
            };

            autoHideTimer.Tick += delegate
            {
                if (completed || dlg.IsDisposed) { autoHideTimer.Stop(); return; }
                countdown--;
                if (countdown > 0)
                {
                    autoHint.Text = countdown + " 秒后将自动缩小到后台继续运行，完成后弹出气泡通知…";
                }
                else
                {
                    minimizeToBackground();
                }
            };

            dlg.SizeChanged += delegate
            {
                if (!completed && dlg.WindowState == FormWindowState.Minimized)
                    minimizeToBackground();
            };

            dlg.FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (!completed)
                {
                    e.Cancel = true;
                    minimizeToBackground();
                }
            };

            btnBackground.Click += delegate { minimizeToBackground(); };

            btnCancel.Click += delegate
            {
                if (completed) { dlg.Close(); return; }
                autoHideTimer.Stop();
                cts.Cancel();
                btnCancel.Enabled = false;
                btnBackground.Enabled = false;
                autoHint.Text = "正在安全停止当前步骤…";
            };

            dlg.Shown += delegate
            {
                autoHideTimer.Start();
            };

            dlg.FormClosed += delegate
            {
                try { autoHideTimer.Stop(); autoHideTimer.Dispose(); } catch { }
                try { cts.Dispose(); } catch { }
                try { dlg.Dispose(); } catch { }
            };

            dlg.Show(owner);

            Task.Run(delegate
            {
                try
                {
                    result = work(
                        delegate(LocalEmbeddingProgress p)
                        {
                            SafeUi(dlg, delegate
                            {
                                stage.Text = p.Message ?? p.Stage;
                                detail.Text = p.CanCancel ? "正在处理，可随时缩小到后台；OneNote 可继续正常使用。" : "此步骤正在完成，请稍候；OneNote 可继续正常使用。";
                                btnCancel.Enabled = p.CanCancel && !completed;
                                SetProgress(bar, p.Percent);
                            });
                        },
                        delegate(IngestProgress p)
                        {
                            SafeUi(dlg, delegate
                            {
                                stage.Text = p.StageText ?? "正在索引笔记…";
                                detail.Text = string.IsNullOrEmpty(p.CurrentFile) ? "正在读取笔记并建立本地索引。" : "当前笔记：" + p.CurrentFile;
                                btnCancel.Enabled = true;
                                SetProgress(bar, p.Percent);
                            });
                        }, cts.Token);
                }
                catch (OperationCanceledException) { result = "操作已取消。"; }
                catch (Exception ex)
                {
                    string reason = ex == null ? null : ex.Message;
                    if (string.IsNullOrWhiteSpace(reason)) reason = "未知错误";
                    result = cts.IsCancellationRequested ? "操作已取消。" : "操作未完成：" + reason;
                }

                SafeUi(dlg, delegate
                {
                    completed = true;
                    autoHideTimer.Stop();
                    bool cancelled = cts.IsCancellationRequested ||
                        (result != null && result.IndexOf("已取消", StringComparison.Ordinal) >= 0);
                    bool ok = !cancelled && result != null && result.StartsWith("索引完成", StringComparison.Ordinal);

                    if (onCompleted != null)
                    {
                        try { onCompleted(result ?? "", ok); } catch { }
                    }

                    if (ok)
                    {
                        if (owner != null)
                        {
                            owner.ShowTrayBalloon(
                                "NoteRAG 首次索引完成",
                                result,
                                ToolTipIcon.Info,
                                delegate { owner.ActivatePanel("kb"); });
                        }
                        dlg.Close();
                        return;
                    }

                    if (cancelled)
                    {
                        if (owner != null) owner.ShowToast("首次索引已取消");
                        dlg.Close();
                        return;
                    }

                    stage.Text = "首次索引未完成";
                    detail.Text = result ?? "流程未完成。";
                    bar.Style = ProgressBarStyle.Continuous;
                    bar.Value = 0;
                    autoHint.Text = "可到「设置 → 🩺 一键诊断 → 📋 一键复制」导出脱敏环境报告排查。";
                    btnBackground.Visible = false;
                    btnCancel.Text = "关闭";
                    btnCancel.Enabled = true;

                    string balloonMsg = result ?? "首次索引失败，点击查看详情。";
                    if (balloonMsg.Length > 180) balloonMsg = balloonMsg.Substring(0, 177) + "…";
                    if (owner != null)
                    {
                        owner.ShowTrayBalloon(
                            "NoteRAG 首次索引失败",
                            balloonMsg,
                            ToolTipIcon.Error,
                            restoreDialog);
                    }
                });
            });
        }

        private static void SetProgress(System.Windows.Forms.ProgressBar bar, double percent)
        {
            if (percent < 0 || percent > 100)
            {
                if (bar.Style != ProgressBarStyle.Marquee) bar.Style = ProgressBarStyle.Marquee;
                return;
            }
            if (bar.Style != ProgressBarStyle.Continuous) bar.Style = ProgressBarStyle.Continuous;
            bar.Value = Math.Max(bar.Minimum, Math.Min(bar.Maximum, (int)Math.Round(percent)));
        }

        private static void SafeUi(Control control, Action action)
        {
            if (control.IsDisposed || !control.IsHandleCreated) return;
            try { control.BeginInvoke(action); } catch { }
        }
    }
}
