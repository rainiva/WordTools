using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace BatchInsertUIE2E
{
    /// <summary>
    /// 高风险确认对话框期间的窗口操作。
    ///
    /// 背景：插件在 Word 的 UI 线程上以模态方式显示确认框，而 E2E 主线程此时正阻塞在
    /// <c>Automation_ShowInsertPhotosForm</c> 的 COM 调用里（自动化模式下执行为同步）。
    /// 因此对话框交互必须完全在 FlaUI 线程上用 Win32 完成：
    /// UIA 桌面树遍历在这种嵌套模态循环里可能长时间阻塞，而窗口枚举/属性读取不会。
    /// </summary>
    internal static class NativeUi
    {
        internal const int WmClose = 0x0010;
        internal const int BmClick = 0x00F5;
        private const byte VkMenu = 0x12;
        private const uint KeyEventFKeyUp = 0x0002;

        internal delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int maxCount);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int maxCount);

        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool IsWindowEnabled(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool BringWindowToTop(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern void SwitchToThisWindow(IntPtr hwnd, bool altTab);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern bool AttachThreadInput(uint attach, uint attachTo, bool attachInput);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool PostMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern void keybd_event(byte virtualKey, byte scanCode, uint flags, UIntPtr extraInfo);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr OpenInputDesktop(uint flags, bool inherit, uint desiredAccess);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool CloseDesktop(IntPtr desktop);

        private const uint DesktopReadObjects = 0x0001;

        /// <summary>
        /// 工作站锁定或已切到安全桌面时，任何应用都无法把窗口切到前台，
        /// 于是「累计前台 3 秒」的门禁在物理上无法执行，必须在证据里如实标注而不是当作失败。
        /// </summary>
        internal static bool IsInteractiveDesktopAvailable()
        {
            var desktop = OpenInputDesktop(0, false, DesktopReadObjects);
            if (desktop == IntPtr.Zero)
            {
                return false;
            }

            CloseDesktop(desktop);
            return true;
        }

        /// <summary>前台被锁屏界面占用（Win10/11 锁屏窗口类 Windows.UI.Core.CoreWindow）。</summary>
        internal static bool IsLockScreenForeground()
        {
            var foreground = GetForegroundWindow();
            if (foreground == IntPtr.Zero)
            {
                return false;
            }

            if (ClassName(foreground).IndexOf("Windows.UI.Core.CoreWindow", StringComparison.Ordinal) < 0)
            {
                return false;
            }

            var title = Text(foreground);
            return title.IndexOf("锁屏", StringComparison.Ordinal) >= 0
                || title.IndexOf("Lock", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        internal static bool IsVisible(IntPtr hwnd)
        {
            return hwnd != IntPtr.Zero && IsWindowVisible(hwnd);
        }

        internal static bool IsAlive(IntPtr hwnd)
        {
            return hwnd != IntPtr.Zero && IsWindow(hwnd);
        }

        internal static bool IsEnabled(IntPtr hwnd)
        {
            return IsWindow(hwnd) && IsWindowEnabled(hwnd);
        }

        /// <summary>跨进程读取窗口标题。对其它进程的窗口直接返回窗口管理器缓存文本，不会阻塞。</summary>
        internal static string Text(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero || !IsWindow(hwnd))
            {
                return string.Empty;
            }

            var buffer = new StringBuilder(512);
            GetWindowText(hwnd, buffer, buffer.Capacity);
            return buffer.ToString();
        }

        internal static string ClassName(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero || !IsWindow(hwnd))
            {
                return string.Empty;
            }

            var buffer = new StringBuilder(256);
            GetClassName(hwnd, buffer, buffer.Capacity);
            return buffer.ToString();
        }

        internal static List<IntPtr> TopLevelWindows()
        {
            var windows = new List<IntPtr>();
            EnumWindows((hwnd, _) => { windows.Add(hwnd); return true; }, IntPtr.Zero);
            return windows;
        }

        internal static List<IntPtr> ChildWindows(IntPtr parent)
        {
            var windows = new List<IntPtr>();
            if (parent == IntPtr.Zero)
            {
                return windows;
            }

            EnumChildWindows(parent, (hwnd, _) => { windows.Add(hwnd); return true; }, IntPtr.Zero);
            return windows;
        }

        internal static IntPtr FindVisibleTopLevelByTitle(string title)
        {
            var found = IntPtr.Zero;
            EnumWindows(
                (hwnd, _) =>
                {
                    if (!IsWindowVisible(hwnd))
                    {
                        return true;
                    }

                    if (!string.Equals(Text(hwnd), title, StringComparison.Ordinal))
                    {
                        return true;
                    }

                    found = hwnd;
                    return false;
                },
                IntPtr.Zero);

            return found;
        }

        internal static IntPtr FindTopLevelByClassName(string className)
        {
            var found = IntPtr.Zero;
            EnumWindows(
                (hwnd, _) =>
                {
                    if (!string.Equals(ClassName(hwnd), className, StringComparison.Ordinal))
                    {
                        return true;
                    }

                    found = hwnd;
                    return false;
                },
                IntPtr.Zero);

            return found;
        }

        internal static bool IsButton(IntPtr hwnd)
        {
            return ClassName(hwnd).IndexOf("BUTTON", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        internal static uint ProcessIdOf(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero)
            {
                return 0;
            }

            GetWindowThreadProcessId(hwnd, out var processId);
            return processId;
        }

        /// <summary>向按钮投递 BM_CLICK；按钮处于禁用状态时窗口过程会忽略它。</summary>
        internal static bool PostButtonClick(IntPtr button)
        {
            return PostMessage(button, BmClick, IntPtr.Zero, IntPtr.Zero);
        }

        internal static bool PostClose(IntPtr hwnd)
        {
            return PostMessage(hwnd, WmClose, IntPtr.Zero, IntPtr.Zero);
        }

        /// <summary>
        /// 强制把窗口切到前台。跨进程 SetForegroundWindow 受前台锁限制，
        /// 这里先用 AttachThreadInput 借用当前前台线程的输入状态，再注入一次 ALT 按键解锁。
        /// </summary>
        internal static bool ForceForeground(IntPtr hwnd)
        {
            if (!IsAlive(hwnd))
            {
                return false;
            }

            for (var attempt = 0; attempt < 4; attempt++)
            {
                if (GetForegroundWindow() == hwnd)
                {
                    return true;
                }

                var foreground = GetForegroundWindow();
                var foregroundThread = foreground == IntPtr.Zero ? 0 : GetWindowThreadProcessId(foreground, out _);
                var currentThread = GetCurrentThreadId();
                var attached = false;
                if (foregroundThread != 0 && foregroundThread != currentThread)
                {
                    attached = AttachThreadInput(currentThread, foregroundThread, true);
                }

                try
                {
                    keybd_event(VkMenu, 0, 0, UIntPtr.Zero);
                    keybd_event(VkMenu, 0, KeyEventFKeyUp, UIntPtr.Zero);
                    BringWindowToTop(hwnd);
                    if (!SetForegroundWindow(hwnd))
                    {
                        SwitchToThisWindow(hwnd, true);
                    }
                }
                finally
                {
                    if (attached)
                    {
                        AttachThreadInput(currentThread, foregroundThread, false);
                    }
                }

                Thread.Sleep(150);
            }

            return GetForegroundWindow() == hwnd;
        }

        internal static IntPtr ForegroundWindow()
        {
            return GetForegroundWindow();
        }
    }
}
