using WordTools.Forms;
using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// <see cref="IBatchInsertRiskConfirmationService"/> 的 WinForms 实现。
    ///
    /// 只有计划需要中间插行或加列时才会被调用；用户拒绝（或关闭窗口）一律返回 false，
    /// 调用方据此在首次写入前终止并保持文档不变。
    /// </summary>
    public sealed class BatchInsertRiskConfirmationDialogAdapter : IBatchInsertRiskConfirmationService
    {
        public bool Confirm(BatchInsertRiskSummary summary)
        {
            if (summary == null || !summary.RequiresConfirmation)
            {
                // 不需要确认的计划不应弹出任何窗口。
                return true;
            }

            using (var dialog = new BatchInsertRiskConfirmationDialog(summary))
            {
                return dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK;
            }
        }
    }
}
