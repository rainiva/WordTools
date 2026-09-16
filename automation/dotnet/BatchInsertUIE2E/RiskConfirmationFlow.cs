using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
using FlaUI.Core.AutomationElements;
using FlaUI.UIA3;

namespace BatchInsertUIE2E
{
    /// <summary>
    /// 真实 FlaUI 路径下的高风险确认门禁。
    ///
    /// 关键约束：自动化模式下 <c>ShowFormAndExecuteIfConfirmed</c> 会同步执行整次插入，
    /// 所以 E2E 主线程从点击「选择文件」起就阻塞在 COM 调用里；确认框出现时 Word 的 UI
    /// 线程在跑模态消息循环。本类因此**不触碰文档 COM**，对话框交互全部走
    /// <see cref="NativeUi"/>（Win32 窗口枚举 + 状态读取），UIA 只在受超时保护的
    /// 后台线程里做交叉校验，避免把测试线程卡死在嵌套模态循环上。
    /// </summary>
    internal static class RiskConfirmationFlow
    {
        private const string DialogTitle = "请确认表格调整";
        private const string PrimaryConfirmText = "确认并开始";
        private const string PrimaryPendingPrefix = "请阅读以上说明";
        private const string SecondaryText = "返回检查";

        private static readonly TimeSpan DialogAppearTimeout = TimeSpan.FromSeconds(60);
        private static readonly TimeSpan EnabledWaitTimeout = TimeSpan.FromSeconds(60);
        private static readonly TimeSpan UiaProbeTimeout = TimeSpan.FromSeconds(6);
        private static readonly TimeSpan WatchdogTimeout = TimeSpan.FromSeconds(150);
        private static readonly TimeSpan DesktopAvailabilityWindow = TimeSpan.FromSeconds(10);

        /// <summary>未配置失焦验证时的前台往返时长：只用于让确认框真正收到 Activated。</summary>
        private static readonly TimeSpan DefaultFocusRoundTrip = TimeSpan.FromMilliseconds(400);

        internal static void StartWatchdog(Dictionary<string, object> payload, UiCasePlan plan)
        {
            if (payload == null)
            {
                return;
            }

            var thread = new Thread(() =>
            {
                var deadline = DateTime.UtcNow.Add(WatchdogTimeout);
                while (DateTime.UtcNow < deadline)
                {
                    if (IsTrue(payload, "risk_flow_completed"))
                    {
                        return;
                    }

                    Thread.Sleep(500);
                }

                // 兜底：FlaUI 线程若卡在模态循环上，主线程会一直阻塞在 COM 调用里。
                // 这里强制关闭 Word 进程的模态窗口，让用例以失败收尾而不是挂死。
                payload["risk_confirm_watchdog_fired"] = true;
                for (var round = 0; round < 60; round++)
                {
                    CloseWordModalWindows();
                    if (IsTrue(payload, "risk_flow_completed"))
                    {
                        return;
                    }

                    Thread.Sleep(1000);
                }
            })
            {
                IsBackground = true,
                Name = "wordtools-risk-watchdog",
            };
            thread.SetApartmentState(ApartmentState.MTA);
            thread.Start();
        }

        internal static bool Handle(Dictionary<string, object> payload, UiCasePlan plan)
        {
            var waitWatch = Stopwatch.StartNew();
            var dialog = IntPtr.Zero;
            while (waitWatch.Elapsed < DialogAppearTimeout)
            {
                dialog = NativeUi.FindVisibleTopLevelByTitle(DialogTitle);
                if (dialog != IntPtr.Zero)
                {
                    break;
                }

                Thread.Sleep(100);
            }

            if (dialog == IntPtr.Zero)
            {
                payload["risk_dialog_seen"] = false;
                payload["risk_confirm_error"] = "risk dialog not found within " + DialogAppearTimeout.TotalSeconds + "s";
                return false;
            }

            payload["risk_dialog_seen"] = true;
            payload["risk_dialog_wait_ms"] = (int)waitWatch.Elapsed.TotalMilliseconds;
            // 正文文本用于核对「表格将从 N 列增加到 M 列」等关键说明（Task 3.2 Step 5）。
            payload["risk_dialog_body_text"] = ReadDialogText(dialog);

            // 之后的计时都以「确认框已出现」为起点：3 秒禁用与失焦暂停都相对这一刻衡量。
            var stopwatch = Stopwatch.StartNew();
            payload["risk_confirm_blur_requested_ms"] = (int)plan.RiskBlurDuration.TotalMilliseconds;

            var primary = FindButton(dialog, IsPrimaryButton);
            var secondary = FindButton(dialog, IsSecondaryButton);
            if (primary == IntPtr.Zero || secondary == IntPtr.Zero)
            {
                payload["risk_confirm_error"] = "risk dialog buttons not found (primary=" + (primary != IntPtr.Zero)
                    + ", secondary=" + (secondary != IntPtr.Zero) + ")";
                NativeUi.PostClose(dialog);
                WaitForGone(dialog, TimeSpan.FromSeconds(10), out _);
                payload["risk_dialog_dismissed"] = !NativeUi.IsAlive(dialog);
                return false;
            }

            // 1) 首次观察：累计前台时间远未满 3 秒，主按钮必须禁用。
            var observedAt = stopwatch.Elapsed;
            payload["risk_confirm_initial_observed_ms"] = (int)observedAt.TotalMilliseconds;
            payload["risk_confirm_initial_text"] = ReadPrimaryText(primary, payload);
            payload["risk_confirm_enabled_before_3s"] = NativeUi.IsEnabled(primary);
            payload["risk_confirm_secondary_text"] = NativeUi.Text(secondary);
            payload["risk_confirm_secondary_enabled"] = NativeUi.IsEnabled(secondary);

            var initialProbe = ProbeUia(primary, invoke: false);
            payload["risk_confirm_uia_initial_available"] = initialProbe.Available;
            if (initialProbe.Available)
            {
                payload["risk_confirm_uia_enabled_before_3s"] = initialProbe.Enabled;
                payload["risk_confirm_uia_name_before_3s"] = initialProbe.Name;
            }
            else
            {
                payload["risk_confirm_uia_initial_error"] = initialProbe.Error ?? string.Empty;
            }

            // 2) 累计前台时间未满 3 秒时尝试继续：必须无法触发执行。
            payload["risk_confirm_premature_attempted"] = true;
            payload["risk_confirm_premature_attempted_ms"] = (int)stopwatch.Elapsed.TotalMilliseconds;
            var prematureProbe = ProbeUia(primary, invoke: true);
            payload["risk_confirm_premature_invoke_error"] = prematureProbe.Error ?? string.Empty;
            if (!prematureProbe.Invoked)
            {
                NativeUi.PostButtonClick(primary);
            }

            Thread.Sleep(400);
            var stillOpen = NativeUi.IsAlive(dialog) && NativeUi.IsAlive(primary);
            var stillCountdown = !string.Equals(NativeUi.Text(primary), PrimaryConfirmText, StringComparison.Ordinal);
            payload["risk_confirm_premature_check_ms"] = (int)stopwatch.Elapsed.TotalMilliseconds;
            payload["risk_confirm_premature_text"] = NativeUi.Text(primary);
            payload["risk_confirm_premature_enabled"] = NativeUi.IsEnabled(primary);
            payload["risk_confirm_premature_blocked"] =
                stillOpen && stillCountdown && !NativeUi.IsEnabled(primary);

            // 前台不可用时（工作站锁定 / 安全桌面）「前台 3 秒」门禁无法执行：
            // 尽早收尾并如实标注，避免把环境限制误报成产品缺陷。
            // 锁定会话的锁屏窗口会短暂出现/消失（显示器休眠、输入唤醒等），
            // 因此先给一小段重试窗口，避免把瞬时状态当成长期不可用。
            var desktopAvailable = false;
            var desktopSamples = new List<string>();
            var desktopDeadline = DateTime.UtcNow.Add(DesktopAvailabilityWindow);
            while (true)
            {
                var inputDesktop = NativeUi.IsInteractiveDesktopAvailable();
                var lockScreen = NativeUi.IsLockScreenForeground();
                desktopSamples.Add(
                    string.Format("{0:HH:mm:ss.fff}:input={1},lockScreen={2}", DateTime.Now, inputDesktop, lockScreen));
                desktopAvailable = inputDesktop && !lockScreen;
                if (desktopAvailable || DateTime.UtcNow >= desktopDeadline)
                {
                    break;
                }

                Thread.Sleep(1000);
            }

            payload["risk_desktop_available"] = desktopAvailable;
            payload["risk_desktop_samples"] = desktopSamples;
            if (!desktopAvailable)
            {
                payload["risk_confirm_error"] =
                    "interactive desktop unavailable (workstation locked or secured desktop)";
                return CloseDialog(payload, dialog);
            }

            // 3) 前台往返：倒计时由窗体的 Activated 事件启动，而 Win32 PostMessage(BM_CLICK)
            // 不会激活窗口；因此自动化必须显式做一次「让出前台 → 抢回前台」的往返，
            // 才等价于真实用户盯着确认框。配置了失焦验证的用例按配置时长执行，
            // 未配置的用例用一次短往返（只为了让确认框真正收到 Activated）。
            var focusRoundTrip = plan.RiskBlurDuration > TimeSpan.Zero
                ? plan.RiskBlurDuration
                : DefaultFocusRoundTrip;
            if (plan.RiskBlurDuration <= TimeSpan.Zero)
            {
                payload["risk_confirm_focus_round_trip_ms"] = (int)focusRoundTrip.TotalMilliseconds;
            }

            RunBlurPhase(payload, dialog, primary, focusRoundTrip);

            // 倒计时只在「累计前台时间」内前进。这里显式把前台还给确认框并记录结果。
            payload["risk_confirm_foreground_before_wait"] = NativeUi.ForceForeground(dialog);

            // 4) 状态等待（不是固定 Sleep）：等真实控件的可用状态翻转。
            var enabled = WaitForEnabled(primary, stopwatch, payload);
            payload["risk_confirm_enabled_after_wait"] = enabled;
            payload["risk_confirm_elapsed_ms"] = (int)stopwatch.Elapsed.TotalMilliseconds;
            payload["risk_confirm_final_text"] = NativeUi.Text(primary);

            var finalProbe = ProbeUia(primary, invoke: false);
            payload["risk_confirm_uia_final_available"] = finalProbe.Available;
            if (finalProbe.Available)
            {
                payload["risk_confirm_uia_enabled_after_wait"] = finalProbe.Enabled;
                payload["risk_confirm_uia_name_after_wait"] = finalProbe.Name;
            }
            else
            {
                payload["risk_confirm_uia_final_error"] = finalProbe.Error ?? string.Empty;
            }

            if (!enabled)
            {
                payload["risk_confirm_error"] = "primary button did not become enabled within "
                    + EnabledWaitTimeout.TotalSeconds + "s";
                return CloseDialog(payload, dialog);
            }

            // 5) 真实点击（先 UIA Invoke，失败则投递 BM_CLICK）。
            var clickProbe = ProbeUia(primary, invoke: true);
            payload["risk_confirm_click_error"] = clickProbe.Error ?? string.Empty;
            var clicked = clickProbe.Invoked;
            if (!clicked && NativeUi.IsAlive(primary))
            {
                clicked = NativeUi.PostButtonClick(primary);
            }

            payload["risk_confirm_clicked"] = clicked;

            var closeWatch = Stopwatch.StartNew();
            var gone = WaitForGone(dialog, TimeSpan.FromSeconds(20), out var polls);
            payload["risk_dialog_close_ms"] = (int)closeWatch.Elapsed.TotalMilliseconds;
            payload["risk_dialog_close_polls"] = polls;
            payload["risk_dialog_dismissed"] = gone;
            return gone;
        }

        /// <summary>主动关闭确认框（等同用户点「返回检查」），保证调用方不会卡在模态窗口上。</summary>
        private static bool CloseDialog(Dictionary<string, object> payload, IntPtr dialog)
        {
            NativeUi.PostClose(dialog);
            var closeWatch = Stopwatch.StartNew();
            var gone = WaitForGone(dialog, TimeSpan.FromSeconds(10), out var polls);
            payload["risk_dialog_close_ms"] = (int)closeWatch.Elapsed.TotalMilliseconds;
            payload["risk_dialog_close_polls"] = polls;
            payload["risk_dialog_dismissed"] = gone;
            return false;
        }

        private static void RunBlurPhase(
            Dictionary<string, object> payload,
            IntPtr dialog,
            IntPtr primary,
            TimeSpan blurDuration)
        {
            var sink = FocusSink.Ensure();
            payload["risk_blur_sink_created"] = sink != IntPtr.Zero;
            if (sink == IntPtr.Zero)
            {
                payload["risk_confirm_blur_confirmed"] = false;
                payload["risk_confirm_blur_error"] = "focus sink window unavailable";
                return;
            }

            payload["risk_confirm_blur_confirmed"] = NativeUi.ForceForeground(sink);

            var blurWatch = Stopwatch.StartNew();
            Thread.Sleep(blurDuration);
            payload["risk_confirm_blur_ms"] = (int)blurWatch.Elapsed.TotalMilliseconds;
            payload["risk_confirm_text_while_blurred"] = NativeUi.Text(primary);
            payload["risk_confirm_enabled_while_blurred"] = NativeUi.IsEnabled(primary);
            payload["risk_confirm_foreground_while_blurred"] = NativeUi.ForegroundWindow() == sink;

            var refocused = NativeUi.ForceForeground(dialog);
            payload["risk_confirm_refocus_confirmed"] = refocused;
            payload["risk_confirm_foreground_after_refocus"] = NativeUi.ForegroundWindow() == dialog;
        }

        private static bool WaitForEnabled(IntPtr primary, Stopwatch stopwatch, Dictionary<string, object> payload)
        {
            var polls = 0;
            while (stopwatch.Elapsed < EnabledWaitTimeout)
            {
                polls++;
                if (!NativeUi.IsAlive(primary))
                {
                    payload["risk_confirm_wait_polls"] = polls;
                    return false;
                }

                if (NativeUi.IsEnabled(primary))
                {
                    payload["risk_confirm_wait_polls"] = polls;
                    return true;
                }

                Thread.Sleep(100);
            }

            payload["risk_confirm_wait_polls"] = polls;
            return false;
        }

        private static bool WaitForGone(IntPtr dialog, TimeSpan timeout, out int polls)
        {
            var stopwatch = Stopwatch.StartNew();
            polls = 0;
            while (stopwatch.Elapsed < timeout)
            {
                polls++;
                if (!NativeUi.IsAlive(dialog))
                {
                    return true;
                }

                Thread.Sleep(100);
            }

            return !NativeUi.IsAlive(dialog);
        }

        /// <summary>拼接确认框内所有子窗口文本，作为「正文」用于核对关键说明。</summary>
        private static string ReadDialogText(IntPtr dialog)
        {
            var parts = new List<string>();
            foreach (var child in NativeUi.ChildWindows(dialog))
            {
                var text = NativeUi.Text(child);
                if (!string.IsNullOrWhiteSpace(text))
                {
                    parts.Add(text.Trim());
                }
            }

            return string.Join(" | ", parts);
        }

        private static IntPtr FindButton(IntPtr dialog, Func<string, bool> predicate)
        {
            foreach (var child in NativeUi.ChildWindows(dialog))
            {
                if (!NativeUi.IsButton(child))
                {
                    continue;
                }

                if (predicate(NativeUi.Text(child)))
                {
                    return child;
                }
            }

            return IntPtr.Zero;
        }

        private static bool IsPrimaryButton(string text)
        {
            return text.StartsWith(PrimaryPendingPrefix, StringComparison.Ordinal)
                || string.Equals(text, PrimaryConfirmText, StringComparison.Ordinal);
        }

        private static bool IsSecondaryButton(string text)
        {
            return string.Equals(text, SecondaryText, StringComparison.Ordinal);
        }

        /// <summary>优先 Win32 窗口文本；WinForms 未把文本下发到窗口时退回 UIA 名称。</summary>
        private static string ReadPrimaryText(IntPtr primary, Dictionary<string, object> payload)
        {
            var win32Text = NativeUi.Text(primary);
            if (!string.IsNullOrEmpty(win32Text))
            {
                payload["risk_confirm_text_source"] = "win32";
                return win32Text;
            }

            var probe = ProbeUia(primary, invoke: false);
            if (probe.Available && !string.IsNullOrEmpty(probe.Name))
            {
                payload["risk_confirm_text_source"] = "uia";
                return probe.Name;
            }

            payload["risk_confirm_text_source"] = "unavailable";
            return string.Empty;
        }

        private static int CloseWordModalWindows()
        {
            var wordFrame = NativeUi.FindTopLevelByClassName("OpusApp");
            var wordProcessId = NativeUi.ProcessIdOf(wordFrame);
            if (wordProcessId == 0)
            {
                return 0;
            }

            var closed = 0;
            foreach (var hwnd in NativeUi.TopLevelWindows())
            {
                if (!NativeUi.IsVisible(hwnd) || NativeUi.ProcessIdOf(hwnd) != wordProcessId)
                {
                    continue;
                }

                var title = NativeUi.Text(hwnd);
                if (title != DialogTitle && title != "提示" && title != "完成" && title != "错误")
                {
                    continue;
                }

                NativeUi.PostClose(hwnd);
                closed++;
            }

            return closed;
        }

        private static bool IsTrue(Dictionary<string, object> payload, string key)
        {
            return payload.TryGetValue(key, out var value) && value is bool flag && flag;
        }

        /// <summary>UIA 只做交叉校验：放在后台 STA 线程上执行，超时即放弃，绝不阻塞测试线程。</summary>
        private static UiaProbeResult ProbeUia(IntPtr hwnd, bool invoke)
        {
            var result = new UiaProbeResult();
            if (!NativeUi.IsAlive(hwnd))
            {
                result.Error = "window-gone";
                return result;
            }

            var done = new ManualResetEventSlim(false);
            var thread = new Thread(() =>
            {
                try
                {
                    using (var automation = new UIA3Automation())
                    {
                        var element = automation.FromHandle(hwnd);
                        if (element == null)
                        {
                            result.Error = "element-not-found";
                            return;
                        }

                        result.Enabled = element.Properties.IsEnabled.Value;
                        result.Name = element.Properties.Name.Value ?? string.Empty;
                        result.Available = true;

                        if (invoke)
                        {
                            element.AsButton()?.Invoke();
                            result.Invoked = true;
                        }
                    }
                }
                catch (Exception ex)
                {
                    result.Error = ex.GetType().Name + ": " + ex.Message;
                }
                finally
                {
                    done.Set();
                }
            })
            {
                IsBackground = true,
                Name = "wordtools-uia-probe",
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();

            if (!done.Wait(UiaProbeTimeout))
            {
                result.Available = false;
                if (string.IsNullOrEmpty(result.Error))
                {
                    result.Error = "uia-probe-timeout";
                }
            }

            return result;
        }

        private sealed class UiaProbeResult
        {
            internal bool Available { get; set; }

            internal bool Enabled { get; set; }

            internal bool Invoked { get; set; }

            internal string Name { get; set; }

            internal string Error { get; set; }
        }

        /// <summary>
        /// 失焦验证用的极小前台窗口：插件把 Word 主窗口作为模态窗口的 owner 并禁用了它，
        /// 所以只能借本进程自己的窗口把前台抢走，再切回确认框。
        /// </summary>
        private static class FocusSink
        {
            private static readonly object Gate = new object();
            private static IntPtr _handle = IntPtr.Zero;

            internal static IntPtr Ensure()
            {
                lock (Gate)
                {
                    if (_handle != IntPtr.Zero && NativeUi.IsAlive(_handle))
                    {
                        return _handle;
                    }

                    var ready = new ManualResetEventSlim(false);
                    var thread = new Thread(() =>
                    {
                        try
                        {
                            var area = Screen.PrimaryScreen.WorkingArea;
                            var form = new Form
                            {
                                Text = "WordToolsFocusSink",
                                Name = "WordToolsFocusSink",
                                FormBorderStyle = FormBorderStyle.None,
                                ShowInTaskbar = false,
                                StartPosition = FormStartPosition.Manual,
                                Location = new Point(area.Right - 2, area.Bottom - 2),
                                Size = new Size(2, 2),
                                TopMost = false,
                            };

                            form.Show();
                            _handle = form.Handle;
                            ready.Set();
                            Application.Run(form);
                        }
                        catch
                        {
                            ready.Set();
                        }
                    })
                    {
                        IsBackground = true,
                        Name = "wordtools-focus-sink",
                    };
                    thread.SetApartmentState(ApartmentState.STA);
                    thread.Start();

                    if (!ready.Wait(TimeSpan.FromSeconds(10)))
                    {
                        return IntPtr.Zero;
                    }

                    return _handle;
                }
            }
        }
    }
}
