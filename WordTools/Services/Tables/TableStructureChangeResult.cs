namespace WordTools.Services.Tables
{
    /// <summary>
    /// 表格结构变更结果。禁止吞异常后继续：每一步结构操作都必须返回明确结果，
    /// 由调用方决定是否继续、是否回滚。
    /// </summary>
    internal sealed class TableStructureChangeResult
    {
        private TableStructureChangeResult(
            bool isSuccess,
            bool changed,
            string code,
            string message,
            int beforeColumnCount,
            int afterColumnCount,
            int beforeRowCount,
            int afterRowCount)
        {
            IsSuccess = isSuccess;
            Changed = changed;
            Code = code ?? string.Empty;
            Message = message ?? string.Empty;
            BeforeColumnCount = beforeColumnCount;
            AfterColumnCount = afterColumnCount;
            BeforeRowCount = beforeRowCount;
            AfterRowCount = afterRowCount;
        }

        public bool IsSuccess { get; }

        /// <summary>是否真的修改了文档结构。拒绝路径必须为 false。</summary>
        public bool Changed { get; }

        public string Code { get; }

        public string Message { get; }

        public int BeforeColumnCount { get; }

        public int AfterColumnCount { get; }

        /// <summary>插行操作前后的行数；不涉及插行时为 0。</summary>
        public int BeforeRowCount { get; }

        public int AfterRowCount { get; }

        internal static TableStructureChangeResult Unchanged(int columnCount)
        {
            return new TableStructureChangeResult(true, false, string.Empty, string.Empty, columnCount, columnCount, 0, 0);
        }

        internal static TableStructureChangeResult Success(int before, int after)
        {
            return new TableStructureChangeResult(true, true, string.Empty, string.Empty, before, after, 0, 0);
        }

        /// <summary>插行的成功结果：行数放在行计数字段，不占用列计数字段。</summary>
        internal static TableStructureChangeResult SuccessRows(int before, int after)
        {
            return new TableStructureChangeResult(true, true, string.Empty, string.Empty, 0, 0, before, after);
        }

        internal static TableStructureChangeResult Reject(
            TableStructureFailureCode code, string message, int before = 0, int after = 0)
        {
            return new TableStructureChangeResult(false, false, code.ToCode(), message, before, after, 0, 0);
        }

        /// <summary>评估通过但仍需执行加列：此时文档尚未被修改。</summary>
        internal static TableStructureChangeResult AllowExpansion(int before, int target)
        {
            return new TableStructureChangeResult(true, false, string.Empty, string.Empty, before, target, 0, 0);
        }
    }

    /// <summary>
    /// 结构变更的固定失败码。取值固定，供自动化断言与用户提示映射使用。
    /// </summary>
    internal enum TableStructureFailureCode
    {
        None,
        ColumnDeleteForbidden,
        ColumnCountMismatch,
        ComplexStructure,
        ColumnAddFailed,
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
                case TableStructureFailureCode.ColumnDeleteForbidden: return "COLUMN_DELETE_FORBIDDEN";
                case TableStructureFailureCode.ColumnCountMismatch: return "COLUMN_COUNT_MISMATCH";
                case TableStructureFailureCode.ComplexStructure: return "COMPLEX_STRUCTURE";
                case TableStructureFailureCode.ColumnAddFailed: return "COLUMN_ADD_FAILED";
                case TableStructureFailureCode.PostconditionFailed: return "POSTCONDITION_FAILED";
                case TableStructureFailureCode.RowInsertFailed: return "ROW_INSERT_FAILED";
                case TableStructureFailureCode.RollbackFailed: return "ROLLBACK_FAILED";
                default: return string.Empty;
            }
        }
    }

    /// <summary>
    /// 列数策略纯函数。
    ///
    /// 不变量：
    /// - 实际列数多于目标列数时永远拒绝，绝不删除用户现有列。
    /// - 实际列数少于目标列数时，只有 Phase 0 真实 Word 闸门通过才允许加列，否则要求严格匹配。
    /// - 复杂结构（合并、受保护对象）不自动调整。
    /// </summary>
    internal static class TableStructurePolicy
    {
        internal static TableStructureChangeResult Evaluate(
            int actualColumnCount,
            int targetColumnCount,
            bool autoExpansionValidated,
            bool complex)
        {
            if (targetColumnCount < 1)
            {
                return TableStructureChangeResult.Reject(
                    TableStructureFailureCode.ColumnCountMismatch,
                    "目标列数非法。",
                    actualColumnCount,
                    actualColumnCount);
            }

            if (actualColumnCount > targetColumnCount)
            {
                return TableStructureChangeResult.Reject(
                    TableStructureFailureCode.ColumnDeleteForbidden,
                    "表格列数多于目标列数；禁止自动删除现有列。",
                    actualColumnCount,
                    actualColumnCount);
            }

            if (actualColumnCount == targetColumnCount)
            {
                return TableStructureChangeResult.Unchanged(actualColumnCount);
            }

            if (complex)
            {
                return TableStructureChangeResult.Reject(
                    TableStructureFailureCode.ComplexStructure,
                    "表格存在合并或受保护结构，无法自动加列。",
                    actualColumnCount,
                    actualColumnCount);
            }

            if (!autoExpansionValidated)
            {
                return TableStructureChangeResult.Reject(
                    TableStructureFailureCode.ColumnCountMismatch,
                    "自动加列技术闸门未通过，本次要求列数严格匹配。",
                    actualColumnCount,
                    actualColumnCount);
            }

            return TableStructureChangeResult.AllowExpansion(actualColumnCount, targetColumnCount);
        }

        /// <summary>是否需要执行加列（Evaluate 返回允许加列时为 true）。</summary>
        internal static bool RequiresExpansion(TableStructureChangeResult evaluation)
        {
            return evaluation != null
                && evaluation.IsSuccess
                && evaluation.AfterColumnCount > evaluation.BeforeColumnCount;
        }
    }
}
