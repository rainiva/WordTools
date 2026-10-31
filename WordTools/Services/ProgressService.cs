using System;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.BatchInsert;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图公共门面；具体运行生命周期由协调器统一编排。
    /// </summary>
    public sealed class ProgressService
    {
        private readonly BatchInsertRunCoordinator _coordinator;
        private readonly IWordApplicationContext _appContext;
        private readonly INotificationService _notification;

        public ProgressService(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService,
            IBatchInsertRiskConfirmationService riskConfirmationService = null)
            : this(
                appContext,
                progressReporter,
                failureDetailsPresenter,
                notificationService,
                riskConfirmationService,
                executionPolicy: null,
                auditSink: null,
                cancellationSignal: new PhysicalEscapeCancellationSignal())
        {
        }

        /// <summary>
        /// 使用显式执行能力策略构造；策略类型是内部能力，不进入公共 API。
        /// 为空时按最保守策略处理（不允许扩列）。
        /// </summary>
        internal ProgressService(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService,
            IBatchInsertRiskConfirmationService riskConfirmationService,
            BatchInsertExecutionPolicy executionPolicy)
            : this(
                appContext,
                progressReporter,
                failureDetailsPresenter,
                notificationService,
                riskConfirmationService,
                executionPolicy,
                auditSink: null,
                cancellationSignal: new PhysicalEscapeCancellationSignal())
        {
        }

        /// <summary>
        /// 带审计汇构造：headless 自动化借此读取生产自报的列策略与回滚结论。
        /// </summary>
        internal ProgressService(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService,
            IBatchInsertRiskConfirmationService riskConfirmationService,
            BatchInsertExecutionPolicy executionPolicy,
            IBatchInsertAuditSink auditSink,
            ICancellationSignal cancellationSignal)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _notification = notificationService;
            _coordinator = new BatchInsertRunCoordinator(
                appContext,
                progressReporter,
                failureDetailsPresenter,
                notificationService,
                cancellationSignal,
                riskConfirmationService,
                executionPolicy,
                auditSink);
        }

        /// <summary>
        /// 唯一的批量插图执行入口。
        /// 请求对象保持 internal，避免把批量执行细节暴露为公共 API；
        /// 公共调用方（Orchestrator）在同一程序集内，仍然可以直接使用。
        /// </summary>
        internal BatchInsertRunResult Run(BatchInsertRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            return Run(request, null);
        }

        /// <summary>
        /// 使用调用方已解析的目标执行；目标仍会在首次写入前复核。
        /// </summary>
        internal BatchInsertRunResult Run(BatchInsertRequest request, BatchInsertTarget target)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            using (var operation = WordOperationGate.TryEnter((object)_appContext.Application ?? _appContext))
            {
                if (operation == null)
                {
                    const string message = "当前 Word 操作尚未结束，请等待完成后再执行。";
                    _notification?.ShowWarning(message, "提示");
                    return new BatchInsertRunResult(request)
                    {
                        Status = BatchInsertRunStatus.Rejected, ErrorMessage = message
                    };
                }
                return _coordinator.Run(request, target);
            }
        }
    }
}
