using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.BatchInsert;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图 Execute 的可注入依赖集合；生产默认仍使用 WinForms + MessageBox。
    /// </summary>
    public sealed class InsertPhotosExecutionServices
    {
        public IProgressReporter ProgressReporter { get; set; }
        public INotificationService NotificationService { get; set; }
        public IFailureDetailsPresenter FailureDetailsPresenter { get; set; }

        /// <summary>
        /// 进度窗取消之外的外部取消信号。真实交互注入物理 ESC，headless 路径注入稳定的未取消信号。
        /// </summary>
        public ICancellationSignal CancellationSignal { get; set; } =
            new PhysicalEscapeCancellationSignal();

        /// <summary>
        /// 高风险结构变更确认服务。为空时 Coordinator 必须拒绝需要确认的计划，
        /// 而不是跳过确认继续写入。
        /// </summary>
        public IBatchInsertRiskConfirmationService RiskConfirmationService { get; set; }

        /// <summary>
        /// 列形策略（内部能力，不暴露给 UI）。
        ///
        /// Phase 6 之后它没有任何开关：列数只读判定、严格匹配、失败即停。
        /// 历史 Task 1.3 Step 6 曾在此打开「自动扩列」，该能力已按
        /// 2026-09-16 列数边界变更整体删除（计划 G2-09：回退依赖 Git，不保留运行时开关）。
        /// </summary>
        internal BatchInsertExecutionPolicy ExecutionPolicy { get; set; } =
            new BatchInsertExecutionPolicy();

        /// <summary>
        /// 审计汇（Task 3.1）：生产运行会把真实列策略、结构变化与回滚结论写入这里。
        /// 生产默认不消费它；headless / FlaUI 自动化注入捕获实现后读取生产自报结论，
        /// 从而不再按用例名推断策略。
        /// </summary>
        public IBatchInsertAuditSink AuditSink { get; set; } = new CapturingBatchInsertAuditSink();

        public static InsertPhotosExecutionServices CreateHeadless(
            int totalFiles,
            int cancelAfterUpdateCount = 0)
        {
            return new InsertPhotosExecutionServices
            {
                ProgressReporter = new HeadlessProgressReporter { CancelAfterUpdateCount = cancelAfterUpdateCount },
                NotificationService = new CapturingNotificationService(),
                FailureDetailsPresenter = new CapturingFailureDetailsPresenter(),
                CancellationSignal = NeverCancellationSignal.Instance,
                ExecutionPolicy = new BatchInsertExecutionPolicy()
            };
        }
    }
}
