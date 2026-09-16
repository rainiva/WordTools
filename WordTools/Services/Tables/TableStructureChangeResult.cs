namespace WordTools.Services.Tables
{
    /// <summary>
    /// 表格结构变更结果。禁止吞异常后继续：每一步结构操作都必须返回明确结果，
    /// 由调用方决定是否继续、是否回滚。
    ///
    /// 2026-09-16 列数边界变更后，本类型只服务于「插行」这一种结构变更；
    /// 加列结果与相关列数策略已随自动扩列能力一并删除。
    /// </summary>
    internal sealed class TableStructureChangeResult
    {
        private TableStructureChangeResult(
            bool isSuccess,
            bool changed,
            string code,
            string message,
            int beforeRowCount,
            int afterRowCount)
        {
            IsSuccess = isSuccess;
            Changed = changed;
            Code = code ?? string.Empty;
            Message = message ?? string.Empty;
            BeforeRowCount = beforeRowCount;
            AfterRowCount = afterRowCount;
        }

        public bool IsSuccess { get; }

        /// <summary>是否真的修改了文档结构。拒绝路径必须为 false。</summary>
        public bool Changed { get; }

        public string Code { get; }

        public string Message { get; }

        /// <summary>插行操作前后的行数；未发生插行时为 0。</summary>
        public int BeforeRowCount { get; }

        public int AfterRowCount { get; }

        /// <summary>插行的成功结果。</summary>
        internal static TableStructureChangeResult SuccessRows(int before, int after)
        {
            return new TableStructureChangeResult(true, true, string.Empty, string.Empty, before, after);
        }

        internal static TableStructureChangeResult Reject(TableStructureFailureCode code, string message)
        {
            return new TableStructureChangeResult(false, false, code.ToCode(), message, 0, 0);
        }
    }

    /// <summary>
    /// 结构变更的固定失败码。取值固定，供自动化断言与用户提示映射使用。
    /// </summary>
    internal enum TableStructureFailureCode
    {
        None,
        PostconditionFailed,
        RowInsertFailed,
        RollbackFailed
    }

    /// <summary>
    /// 失败码到固定字符串的映射。对外始终使用固定的 SCREAMING_SNAKE 常量，
    /// 避免枚举重命名或序列化方式变化影响自动化断言。
    /// </summary>
    internal static class TableStructureFailureCodeExtensions
    {
        internal static string ToCode(this TableStructureFailureCode code)
        {
            switch (code)
            {
                case TableStructureFailureCode.PostconditionFailed: return "POSTCONDITION_FAILED";
                case TableStructureFailureCode.RowInsertFailed: return "ROW_INSERT_FAILED";
                case TableStructureFailureCode.RollbackFailed: return "ROLLBACK_FAILED";
                default: return string.Empty;
            }
        }
    }
}
