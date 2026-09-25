using System;
using System.Windows.Forms;
using WordTools.Services;
using WordTools.Services.Abstractions;

namespace WordTools.Tests.TestInfrastructure
{
    /// <summary>
    /// 默认无界面门禁（INV-TEST-HEADLESS）的抛错替身族：任何成员被调用即抛
    /// <c>InvalidOperationException("Unexpected plugin UI: ...")</c>，把「测试路径本不该触碰
    /// 真实 UI」从被动约定升级为主动断言——误接真实通知/进度/确认/详情弹窗的用例会立即失败，
    /// 而不是静默弹出一个 MessageBox 或顶层窗体。
    /// 需要确认结果的测试必须显式预设返回值（见风险确认与失败详情两个替身），不得打开对话框。
    /// 契约由 <see cref="NoUnexpectedPluginUiTests"/> 的抛错用例锁定。
    /// </summary>
    public sealed class ThrowingNotificationService : INotificationService
    {
        public void ShowInformation(string message, string title)
        {
            throw Unexpected("notification-information", title);
        }

        public void ShowWarning(string message, string title)
        {
            throw Unexpected("notification-warning", title);
        }

        public void ShowError(string message, string title)
        {
            throw Unexpected("notification-error", title);
        }

        public DialogResult ShowQuestion(
            string message,
            string title,
            MessageBoxButtons buttons,
            MessageBoxIcon icon)
        {
            throw Unexpected("notification-question", title);
        }

        private static InvalidOperationException Unexpected(string kind, string title)
        {
            return new InvalidOperationException("Unexpected plugin UI: " + kind + "/" + title);
        }
    }

    /// <summary>进度窗替身：Show/Close/UpdateProgress/完成回调/属性读取一律抛错。</summary>
    public sealed class ThrowingProgressReporter : IProgressReporter
    {
        public void Show()
        {
            throw new InvalidOperationException("Unexpected plugin UI: progress-window/(ProgressForm)");
        }

        public void Close()
        {
            throw new InvalidOperationException("Unexpected plugin UI: progress-close/(ProgressForm)");
        }

        public void UpdateProgress(int current, int total, string currentFile, TimeSpan elapsed)
        {
            throw new InvalidOperationException("Unexpected plugin UI: progress-update/" + currentFile);
        }

        public void ShowCompletion(int successCount, int failCount, double totalSeconds)
        {
            throw new InvalidOperationException("Unexpected plugin UI: progress-completion/(ProgressForm)");
        }

        public bool IsCancelled
        {
            get { throw new InvalidOperationException("Unexpected plugin UI: progress-cancel-probe/(ProgressForm)"); }
        }

        public IntPtr Handle
        {
            get { throw new InvalidOperationException("Unexpected plugin UI: progress-handle/(ProgressForm)"); }
        }
    }

    /// <summary>
    /// 高风险确认替身：未预设结果时调用 <see cref="Confirm"/> 即抛（真实实现会弹出
    /// BatchInsertRiskConfirmationDialog）；预设后直接返回该值，永不打开对话框。
    /// </summary>
    public sealed class ThrowingBatchInsertRiskConfirmationService : IBatchInsertRiskConfirmationService
    {
        public bool? PresetConfirmResult { get; set; }

        public bool Confirm(BatchInsertRiskSummary summary)
        {
            if (!PresetConfirmResult.HasValue)
            {
                throw new InvalidOperationException(
                    "Unexpected plugin UI: risk-confirmation/(BatchInsertRiskConfirmationDialog)");
            }

            return PresetConfirmResult.Value;
        }
    }

    /// <summary>
    /// 失败详情替身：未预设结果时调用 <see cref="ShowDetails"/> 即抛（真实实现会弹出
    /// FailureDetailsForm）；预设后直接返回该值。
    /// </summary>
    public sealed class ThrowingFailureDetailsPresenter : IFailureDetailsPresenter
    {
        public bool? PresetCopyRequested { get; set; }

        public bool ShowDetails(
            string summary,
            System.Collections.Generic.List<(string fileName, string errorReason)> failures,
            System.Collections.Generic.List<int> mergedCellRows,
            System.Collections.Generic.List<string> overwriteWarnings)
        {
            if (!PresetCopyRequested.HasValue)
            {
                throw new InvalidOperationException(
                    "Unexpected plugin UI: failure-details/(FailureDetailsForm)");
            }

            return PresetCopyRequested.Value;
        }
    }
}
