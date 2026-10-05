using System.Collections.Generic;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 一次运行「模式差异」的唯一表达点（V2 Task 10）。
    ///
    /// 普通模式与接续模式共用 <see cref="BatchInsertRunSession"/> 的时序，接口上七个成员就是
    /// 全部的差异面：取消策略、否决原因是否进基准日志、新行列形、进入/退出执行段、写入、结果呈现。
    /// 任何新差异都必须落在这里，不允许再复制一条生命周期。
    /// </summary>
    internal interface IBatchInsertModeExecution
    {
        /// <summary>取消时是保留已完成项还是整次回滚。</summary>
        BatchInsertCancellationPolicy CancellationPolicy { get; }

        /// <summary>
        /// 历史差异（用户裁定各自保留）：风险确认被否决时，普通模式会把原因写进基准日志的
        /// ErrorMessage 字段，接续模式只写状态。
        /// </summary>
        bool ReportsRejectionReasonInBenchmark { get; }

        /// <summary>收尾审计需要的新行列形处置，由执行器在真正插行时确定。</summary>
        string NewRowShape { get; }

        /// <summary>进入写入阶段前的一次性准备（高性能模式、编号撤销会话）；接续模式还在这里读起始编号并组装上下文与执行器，因为基线里它们早于进度窗。</summary>
        void EnterRunScope(BatchInsertRunResult run, BatchInsertPreparedRun prepared);

        /// <summary>无论写入成功、失败还是抛异常，都必须且只被调用一次。</summary>
        void ExitRunScope(BatchInsertRunResult run);

        /// <summary>
        /// 按计划写入文档。<paramref name="writes"/> 用来声明「首次真实写入已开始」，
        /// 会话据此决定失败时是否整次回滚；恢复边界本身不会交给模式。
        /// 执行期异常由模式自己分类并转成结论；逃逸出本方法的异常按运行级错误处理，会话不做分类。
        /// </summary>
        BatchInsertModeOutcome Execute(
            BatchInsertRunResult run,
            BatchInsertPreparedRun prepared,
            IBatchInsertWriteMarker writes);

        /// <summary>
        /// 结果呈现（含进度窗与提示框的先后顺序）。会话保证本方法每次运行最多调用一次；
        /// 允许把 <see cref="BatchInsertRunResult.Status"/> 细化为完成/带告警/带失败。
        /// </summary>
        void PresentResult(BatchInsertRunResult run, BatchInsertModeOutcome outcome);
    }

    /// <summary>
    /// 模式执行的结论。全部字段来自真实执行期计数，不得由用例名推断。
    /// </summary>
    internal sealed class BatchInsertModeOutcome
    {
        internal bool Succeeded { get; set; }

        /// <summary>结构性/状态性失败：需要整次回滚。</summary>
        internal bool FatalFailure { get; set; }

        internal string Error { get; set; }

        internal int SuccessCount { get; set; }

        internal int FailureCount { get; set; }

        internal int ProcessedCount { get; set; }

        internal int MergedCellCount { get; set; }

        internal int InsertedOwnedRowCount { get; set; }

        internal int NormalizedOwnedRowCount { get; set; }

        internal IReadOnlyList<string> ObservedPassiveNumberingChanges { get; set; }
            = BatchInsertRunAudit.SnapshotObservedChanges(null);

        /// <summary>
        /// 两种模式共用的结论映射：字段只允许来自真实执行期计数，<paramref name="fatalFailure"/>
        /// 由各模式自己判定（普通看故障分类，接续把任何未成功都视为致命）。
        /// 上下文为 null 是防御分支：现生命周期下进入段出错直接落会话的运行级 catch，生产不可达。
        /// </summary>
        internal static BatchInsertModeOutcome FromContext(
            BatchInsertContext context,
            bool succeeded,
            bool fatalFailure,
            string error)
        {
            if (context == null)
            {
                return new BatchInsertModeOutcome { Succeeded = false, FatalFailure = true, Error = error };
            }

            return new BatchInsertModeOutcome
            {
                Succeeded = succeeded,
                FatalFailure = fatalFailure,
                Error = error,
                SuccessCount = context.SuccessCount,
                FailureCount = context.FailCount,
                ProcessedCount = context.ProcessedCount,
                MergedCellCount = context.MergedCellRows.Count,
                InsertedOwnedRowCount = context.InsertedOwnedRowCount,
                NormalizedOwnedRowCount = context.NormalizedOwnedRowCount,
                ObservedPassiveNumberingChanges = BatchInsertRunAudit.SnapshotObservedChanges(context.NumberingBoundary?.PassiveChanges),
            };
        }
    }
}
