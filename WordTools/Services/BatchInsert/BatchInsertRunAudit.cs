namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 一次批量插图的可审计结论（发布阻断修复计划 Task 3.1）。
    ///
    /// 设计约束：所有字段都由生产执行过程产生，测试用例不得按用例名推断；
    /// 因此验收收据可以据此区分「严格列匹配」「确认后扩列」「拒绝」与「已回滚」。
    /// </summary>
    public sealed class BatchInsertRunAudit
    {
        internal BatchInsertRunAudit(
            string columnPolicy,
            int columnsBefore,
            int columnsAfter,
            bool structureChanged,
            bool riskConfirmationRequired,
            bool? riskConfirmationAccepted,
            bool rollbackRequired,
            bool rollbackAttempted,
            bool? rollbackSucceeded,
            bool writeStarted)
        {
            ColumnPolicy = columnPolicy ?? BatchInsertColumnPolicy.ExactMatch;
            ColumnsBefore = columnsBefore;
            ColumnsAfter = columnsAfter;
            StructureChanged = structureChanged;
            RiskConfirmationRequired = riskConfirmationRequired;
            RiskConfirmationAccepted = riskConfirmationAccepted;
            RollbackRequired = rollbackRequired;
            RollbackAttempted = rollbackAttempted;
            RollbackSucceeded = rollbackSucceeded;
            WriteStarted = writeStarted;
        }

        /// <summary>
        /// 列策略：<see cref="BatchInsertColumnPolicy"/> 中的固定取值。
        /// </summary>
        public string ColumnPolicy { get; }

        public int ColumnsBefore { get; }

        public int ColumnsAfter { get; }

        /// <summary>本次运行结束时表格列数是否与开始时不同（回滚后为 false）。</summary>
        public bool StructureChanged { get; }

        /// <summary>计划是否要求高风险结构变更确认。</summary>
        public bool RiskConfirmationRequired { get; }

        /// <summary>用户是否接受了确认；未询问时为 null。</summary>
        public bool? RiskConfirmationAccepted { get; }

        /// <summary>本次是否建立了操作级恢复边界（Required 恢复会话）。</summary>
        public bool RollbackRequired { get; }

        /// <summary>是否真的执行过整次回滚（Undo）。</summary>
        public bool RollbackAttempted { get; }

        /// <summary>整次回滚是否成功；未执行回滚时为 null。</summary>
        public bool? RollbackSucceeded { get; }

        /// <summary>是否已经产生过文档写入（拒绝与取消确认路径为 false）。</summary>
        public bool WriteStarted { get; }
    }

    /// <summary>列策略取值的唯一来源，测试与收据都按这里的字符串核对。</summary>
    public static class BatchInsertColumnPolicy
    {
        /// <summary>列数与每行图片数一致，无需结构变更。</summary>
        public const string ExactMatch = "exact-match";

        /// <summary>列数不足且用户确认后自动扩列。</summary>
        public const string ExpandWithConfirmation = "expand-with-confirmation";

        /// <summary>需要扩列但用户拒绝（或确认服务缺失），文档不变。</summary>
        public const string ExpandDeclined = "expand-declined";

        /// <summary>列数多于每行图片数：为避免删列一律拒绝。</summary>
        public const string RejectNoDelete = "reject-no-delete";

        /// <summary>列数不足但扩列能力关闭：要求严格匹配，拒绝且不写入。</summary>
        public const string RejectStrictMismatch = "reject-strict-mismatch";
    }

    /// <summary>审计结论的接收方。生产默认不需要，headless 自动化注入捕获实现。</summary>
    public interface IBatchInsertAuditSink
    {
        void Record(BatchInsertRunAudit audit);
    }

    /// <summary>捕获最近一次审计结论的实现，供自动化读取生产自报结论。</summary>
    public sealed class CapturingBatchInsertAuditSink : IBatchInsertAuditSink
    {
        public BatchInsertRunAudit Last { get; private set; }

        public int RecordCount { get; private set; }

        public void Record(BatchInsertRunAudit audit)
        {
            Last = audit;
            RecordCount++;
        }
    }
}
