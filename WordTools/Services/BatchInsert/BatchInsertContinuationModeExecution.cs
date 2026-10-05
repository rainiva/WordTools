using System;
using WordTools.Services.Numbering;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 接续批量插图的模式实现（V2 Task 10）。
    ///
    /// 接续取消与失败均整次回滚，按计划坐标写入并保留接续呈现顺序。
    /// 接续不进入高性能模式、不建编号撤销会话、也从不填充分段耗时（计时字段保持历史口径）。
    /// </summary>
    internal sealed class BatchInsertContinuationModeExecution : IBatchInsertModeExecution
    {
        private readonly WordBatchInsertRunPorts _ports;
        private readonly Func<IBatchInsertContinuationWriter> _executorFactory;

        private BatchInsertPreparedRun _prepared;
        private BatchInsertContext _context;
        private IBatchInsertContinuationWriter _executor;
        private int _startNumber = 1;
        private string _startNumberSource;

        internal BatchInsertContinuationModeExecution(WordBatchInsertRunPorts ports, Func<IBatchInsertContinuationWriter> executorFactory = null)
        {
            _ports = ports ?? throw new ArgumentNullException(nameof(ports));
            _executorFactory = executorFactory;
        }

        /// <summary>接续模式没有「保留已完成项」这一档：取消同样整次回滚。</summary>
        public BatchInsertCancellationPolicy CancellationPolicy => BatchInsertCancellationPolicy.RollbackEntireOperation;

        public bool ReportsRejectionReasonInBenchmark => false;

        public string NewRowShape => _context?.NewRowShape ?? BatchInsertNewRowShape.NotNeeded;

        public void EnterRunScope(BatchInsertRunResult run, BatchInsertPreparedRun prepared)
        {
            // 基线序：读起始编号 :669-673 → 组装上下文 :677-702 → 构造执行器 :704 → 进度窗 :708。
            // 这三步都在进度窗之前，失败属运行级错误；普通模式相反，它的组装在进度窗之后。
            _prepared = prepared;
            _startNumber = BatchInsertNumberingStart.CalculateNextSequenceNumber(_ports.Table, _ports.Target, run.Request, prepared, out _startNumberSource);

            var target = _ports.Target;
            _context = BatchInsertExecutorHelpers.NewBatchInsertContext(
                run.Request,
                target,
                _ports.Table,
                prepared,
                _ports.Telemetry,
                _ports.RecoverySession,
                _ports.App,
                _ports.Progress,
                _ports.Escape,
                // 历史口径：接续始终按选图来源记账，即使入口来自文件夹模式。
                "SelectedFiles",
                null,
                new NumberingOperationResult(),
                _startNumber, _startNumberSource);

            _executor = _executorFactory != null ? _executorFactory() : new BatchInsertContinuationExecutor(_ports.App, _ports.Progress, _ports.Escape);
        }

        public void ExitRunScope(BatchInsertRunResult run)
        {
            // 接续模式没有需要在退出段收尾的资源；进度窗关闭由运行收尾唯一执行一次。
        }

        public BatchInsertModeOutcome Execute(
            BatchInsertRunResult run,
            BatchInsertPreparedRun prepared,
            IBatchInsertWriteMarker writes)
        {
            string boundaryError;
            if (!BatchInsertNumberingBoundary.TryCapture(_context, prepared.Plan, out boundaryError)
                || !BatchInsertContinuationExecutor.TryPrepare(_context, prepared.Plan, out boundaryError))
                return BuildOutcome(false, boundaryError);
            _context.AttachWriteMarker(writes);

            bool succeeded;
            string error;
            try
            {
                succeeded = _executor.Execute(_context, prepared.Plan, out error);
            }
            catch (Exception ex)
            {
                // 历史口径：接续的执行期异常不做分类，直接用原始消息，且必然整次回滚。
                return BuildOutcome(false, ex.Message);
            }

            return BuildOutcome(succeeded, error);
        }

        public void PresentResult(BatchInsertRunResult run, BatchInsertModeOutcome outcome)
        {
            var stageSeconds = _ports.Telemetry.Stage.Elapsed.TotalSeconds;

            if (run.Status == BatchInsertRunStatus.RollbackFailed)
            {
                _ports.ShowCompletion(0, 0, stageSeconds);
                _ports.ShowError("本次接续未能恢复到执行前状态，请手工检查文档：\n" + run.BenchmarkError);
                return;
            }

            if (!outcome.Succeeded)
            {
                // 已经整次回滚：会话把计数复位为「零成功 + 写前校验失败项」。
                _ports.ShowCompletion(run.SuccessCount, run.FailureCount, stageSeconds);
                _ports.ShowWarning(
                    (run.Cancelled ? "已取消本次接续。" : "本次接续失败。")
                    + "文档已恢复到执行前的状态。\n原因：" + (run.ErrorMessage ?? "未知错误"));
                return;
            }

            _ports.ShowCompletion(run.SuccessCount, run.FailureCount, stageSeconds);
            if (run.FailureCount > 0)
            {
                run.Status = BatchInsertRunStatus.CompletedWithFailures;
                _ports.Results.ShowInsertionSummary(
                    run.SuccessCount,
                    run.FailureCount,
                    string.Format("{0:F1}秒", stageSeconds),
                    string.Empty,
                    _context.FailedFiles,
                    _context.MergedCellRows,
                    _context.OverwriteWarnings);
                return;
            }

            _ports.ShowInformation(
                string.Format(
                    "接续完成：成功 {0} 张，失败 {1} 张，新增 {2} 个图片行、{3} 个描述行。\n耗时: {4:F1}秒",
                    run.SuccessCount,
                    run.FailureCount,
                    _prepared.Plan.InsertedImageRowCount,
                    _prepared.Plan.InsertedDescriptionRowCount,
                    stageSeconds));
        }

        private BatchInsertModeOutcome BuildOutcome(bool succeeded, string error)
        {
            // 接续模式没有「单文件失败可继续」的语义：任何未成功都是致命失败，必须整次回滚。
            // 上下文尚未建立时，工厂会无条件按致命失败返回（与普通模式同一处兜底）。
            return BatchInsertModeOutcome.FromContext(_context, succeeded, !succeeded, error);
        }
    }
}
