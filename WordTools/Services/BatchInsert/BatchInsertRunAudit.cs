using System.Collections.Generic;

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
            bool writeStarted,
            string newRowShape = null,
            IEnumerable<string> observedPassiveNumberingChanges = null)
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
            NewRowShape = newRowShape ?? BatchInsertNewRowShape.NotNeeded;
            ObservedPassiveNumberingChanges = SnapshotObservedChanges(observedPassiveNumberingChanges);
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

        /// <summary>
        /// 新增行的列形处置：<see cref="BatchInsertNewRowShape"/> 中的固定取值。
        ///
        /// 与 <see cref="ColumnPolicy"/> 分开记录：列策略描述的是「既有表格列数是否被接受」，
        /// 而这里描述的是唯一允许的结构例外「本次新增行的列形是怎么来的」。
        /// </summary>
        public string NewRowShape { get; }

        /// <summary>Passive template-list changes observed during the attempt, including attempts later rolled back.
        /// These observations describe execution evidence, not the document's final retained state.</summary>
        public IReadOnlyList<string> ObservedPassiveNumberingChanges { get; }

        internal static IReadOnlyList<string> SnapshotObservedChanges(IEnumerable<string> changes)
        {
            return new List<string>(changes ?? new string[0]).AsReadOnly();
        }
    }

    /// <summary>新增行列形处置取值的唯一来源（发布阻断修复计划 Task 8.1 Step 1）。</summary>
    public static class BatchInsertNewRowShape
    {
        /// <summary>本次计划不需要新增任何行。</summary>
        public const string NotNeeded = "not-needed";

        /// <summary>新增行直接继承了与模板一致的列数，只做了验证。</summary>
        public const string InheritedMatch = "inherited-match";

        /// <summary>新增行继承了异常列形，已按可信模板拆分并恢复宽度。</summary>
        public const string NormalizedOwnedRow = "normalized-owned-row";

        /// <summary>新增行列形不可安全恢复：整次失败，未继续写入。</summary>
        public const string Rejected = "rejected";

        /// <summary>已恢复的列形随后被操作级回滚撤销，文档回到执行前。</summary>
        public const string RolledBack = "rolled-back";
    }

    /// <summary>列策略取值的唯一来源，测试与收据都按这里的字符串核对。</summary>
    public static class BatchInsertColumnPolicy
    {
        /// <summary>可信普通行的列数与每行图片数一致，继续执行。</summary>
        public const string ExactMatch = "exact-match";

        /// <summary>可信普通行可读但列数不同：拒绝，且不提供继续入口。</summary>
        public const string RejectMismatch = "reject-mismatch";

        /// <summary>列形无法可靠判定：拒绝，并引导用户把光标放到普通未合并图片行。</summary>
        public const string RejectUndetermined = "reject-undetermined";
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
