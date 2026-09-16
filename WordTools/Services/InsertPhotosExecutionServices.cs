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
        /// 执行能力策略（内部能力，不暴露给 UI）。默认关闭自动扩列：
        /// 只有完整计划、确认与 Required 恢复全部接通后才允许在生产的同一次提交中改为开启。
        /// </summary>
        internal BatchInsertExecutionPolicy ExecutionPolicy { get; set; } =
            new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false);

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
