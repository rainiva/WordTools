using WordTools.Services.Abstractions;

namespace WordTools.Services.Numbering
{
    internal static class NumberingResultNotifier
    {
        public static void Show(INotificationService notification, NumberingOperationResult result)
        {
            if (notification == null || result == null)
            {
                return;
            }

            if (result.IsSuccess)
            {
                notification.ShowInformation("表格编号已刷新完成！", "成功");
                return;
            }

            if (result.IsNoOp)
            {
                notification.ShowInformation("未发现需要刷新的编号。", "完成");
                return;
            }

            if (result.IsPartial)
            {
                notification.ShowWarning(
                    string.Format(
                        "编号部分完成：成功 {0}/{1}。\n{2}",
                        result.Succeeded,
                        result.Attempted,
                        string.Join("\n", result.Failures)),
                    "编号未完全完成");
                return;
            }

            notification.ShowError(
                "编号刷新失败：" + string.Join("\n", result.Failures),
                "错误");
        }
    }
}
