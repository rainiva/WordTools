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
        /// 高风险结构变更确认服务。为空时 Coordinator 必须拒绝需要确认的计划，
        /// 而不是跳过确认继续写入。
        /// </summary>
        public IBatchInsertRiskConfirmationService RiskConfirmationService { get; set; }

        /// <summary>
        /// 执行能力策略（内部能力，不暴露给 UI）。
        ///
        /// Task 1.3 Step 6：完整计划、结构确认与 Required 恢复已经全部接通，因此在同一次提交里
        /// 把生产默认值从关闭改为开启。开启后，列数不足只会在「计划包含加列动作 + 用户确认 +
        /// 操作级恢复会话」三者同时成立时执行；列数多于每行图片数仍然一律拒绝。
        /// 该值不是用户设置，不允许通过 UI 或注册表绕过。
        /// </summary>
        internal BatchInsertExecutionPolicy ExecutionPolicy { get; set; } =
            new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: true);

        /// <summary>
        /// 审计汇（Task 3.1）：生产运行会把真实列策略、结构变化与回滚结论写入这里。
        /// 生产默认不消费它；headless / FlaUI 自动化注入捕获实现后读取生产自报结论，
        /// 从而不再按用例名推断策略。
        /// </summary>
        public IBatchInsertAuditSink AuditSink { get; set; } = new CapturingBatchInsertAuditSink();

        public static InsertPhotosExecutionServices CreateHeadless(
            int totalFiles,
            int cancelAfterUpdateCount = 0,
            bool autoColumnExpansionEnabled = false)
        {
            return new InsertPhotosExecutionServices
            {
                ProgressReporter = new HeadlessProgressReporter { CancelAfterUpdateCount = cancelAfterUpdateCount },
                NotificationService = new CapturingNotificationService(),
                FailureDetailsPresenter = new CapturingFailureDetailsPresenter(),
                ExecutionPolicy = new BatchInsertExecutionPolicy(autoColumnExpansionEnabled)
            };
        }
    }
}
