using System;
using System.Globalization;
using System.Text;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 自动化结果的只读投影。只从本次正式结果构造，不从日志、通知或文档侧效果推断成功。
    /// 不携带请求路径及文件清单，避免公开 COM 回执暴露不必要的输入信息。
    /// </summary>
    public sealed class BatchInsertAutomationReceipt
    {
        internal BatchInsertAutomationReceipt(BatchInsertRunResult result)
        {
            if (result == null) throw new ArgumentNullException(nameof(result));
            Status = result.Status;
            Error = result.ErrorMessage;
            Cancelled = result.Cancelled;
            SuccessCount = result.SuccessCount;
            FailureCount = result.FailureCount;
            ProcessedCount = result.ProcessedCount;
            RollbackAttempted = result.Audit?.RollbackAttempted ?? false;
            RollbackSucceeded = result.Audit?.RollbackSucceeded ?? false;
        }

        public string Status { get; }
        public string Error { get; }
        public bool Cancelled { get; }
        public int SuccessCount { get; }
        public int FailureCount { get; }
        public int ProcessedCount { get; }
        public bool RollbackAttempted { get; }
        public bool RollbackSucceeded { get; }
        public bool Succeeded => Status == BatchInsertRunStatus.Completed
            || Status == BatchInsertRunStatus.CompletedWithWarnings;

        /// <summary>JSON 为 COM 稳定边界，避免客户端依赖内部类型或日志格式。</summary>
        public string ToJson()
        {
            return "{\"status\":" + Quote(Status) + ",\"succeeded\":" + Bool(Succeeded)
                + ",\"cancelled\":" + Bool(Cancelled) + ",\"error\":" + Quote(Error)
                + ",\"success_count\":" + SuccessCount.ToString(CultureInfo.InvariantCulture)
                + ",\"failure_count\":" + FailureCount.ToString(CultureInfo.InvariantCulture)
                + ",\"processed_count\":" + ProcessedCount.ToString(CultureInfo.InvariantCulture)
                + ",\"rollback_attempted\":" + Bool(RollbackAttempted)
                + ",\"rollback_succeeded\":" + Bool(RollbackSucceeded) + "}";
        }

        private static string Bool(bool value) => value ? "true" : "false";

        private static string Quote(string value)
        {
            if (value == null) return "null";
            var text = new StringBuilder("\"");
            foreach (char character in value)
            {
                if (character == '"' || character == '\\') text.Append('\\').Append(character);
                else if (character < 32) text.Append("\\u").Append(((int)character).ToString("x4", CultureInfo.InvariantCulture));
                else text.Append(character);
            }
            return text.Append('"').ToString();
        }
    }
}
