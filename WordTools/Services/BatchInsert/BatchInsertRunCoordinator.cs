using System;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图运行入口，只负责装配。
    /// 本类持有构造参数，每次运行装配一套端口与一个模式实现，然后交给唯一生命周期
    /// <see cref="BatchInsertRunSession"/>。时序、闸门语义、审计构造都不在这里，
    /// 因此这里不可能再长出第二条写入路径。
    /// </summary>
    internal sealed class BatchInsertRunCoordinator
    {
        private readonly IWordApplicationContext _appContext;
        private readonly IProgressReporter _progressReporter;
        private readonly IFailureDetailsPresenter _failureDetailsPresenter;
        private readonly INotificationService _notificationService;
        private readonly IBatchInsertRiskConfirmationService _riskConfirmationService;
        private readonly BatchInsertExecutionPolicy _executionPolicy;
        private readonly IBatchInsertAuditSink _auditSink;
        private readonly ICancellationSignal _cancellationSignal;
        internal BatchInsertRunCoordinator(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService,
            ICancellationSignal cancellationSignal,
            IBatchInsertRiskConfirmationService riskConfirmationService = null,
            BatchInsertExecutionPolicy executionPolicy = null,
            IBatchInsertAuditSink auditSink = null)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _failureDetailsPresenter = failureDetailsPresenter;
            _notificationService = notificationService;
            _riskConfirmationService = riskConfirmationService;
            _executionPolicy = executionPolicy;
            _auditSink = auditSink;
            _cancellationSignal = cancellationSignal ?? throw new ArgumentNullException(nameof(cancellationSignal));
        }
        /// <summary>
        /// 唯一的批量插图执行入口；模式、来源路径和选项全部来自请求对象本身。
        /// </summary>
        internal BatchInsertRunResult Run(BatchInsertRequest request)
        {
            return Run(request, null);
        }

        /// <summary>
        /// 使用调用方已解析的目标执行。
        /// 用于「目标已捕获、全局 Selection 之后可能漂移」的场景；目标仍会在首次写入前复核。
        /// </summary>
        internal BatchInsertRunResult Run(BatchInsertRequest request, BatchInsertTarget preResolvedTarget)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            var ports = new WordBatchInsertRunPorts(
                _appContext,
                _progressReporter,
                _failureDetailsPresenter,
                _notificationService,
                _riskConfirmationService,
                _executionPolicy,
                _auditSink,
                _cancellationSignal);

            // 模式选择是唯一分叉点；两种模式的其余差异各自待在自己的槽位里。
            IBatchInsertModeExecution mode = request.IsContinuation
                ? new BatchInsertContinuationModeExecution(ports)
                : (IBatchInsertModeExecution)new BatchInsertNormalModeExecution(ports);

            return new BatchInsertRunSession(ports).Run(request, preResolvedTarget, mode);
        }
    }
}
