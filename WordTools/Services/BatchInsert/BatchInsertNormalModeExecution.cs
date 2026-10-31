using System;
using WordTools.Services.Adapters;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Numbering;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 普通批量插图的模式实现。
    ///
    /// 保留普通模式的高性能与编号撤销会话、行供给、呈现文案及停表时点。
    /// </summary>
    internal sealed class BatchInsertNormalModeExecution : IBatchInsertModeExecution
    {
        private readonly WordBatchInsertRunPorts _ports;
        private readonly Func<IBatchInsertNormalPlanActions> _actionsFactory;

        private BatchInsertContext _context;
        private NumberingUndoSession _numberingUndoSession;
        private readonly NumberingOperationResult _numberingResult = new NumberingOperationResult();

        // 刷新节奏按本次文件数推导；与历史一致，只有文件夹模式才放开内存清理间隔。
        private int _memoryCleanInterval = 50;
        private int _fullGcInterval;
        private int _statusBarUpdateInterval = 1;
        private int _startNumber = 1;
        private string _startNumberSource;
        private IDisposable _executionTiming;

        internal BatchInsertNormalModeExecution(WordBatchInsertRunPorts ports, Func<IBatchInsertNormalPlanActions> actionsFactory = null)
        {
            _ports = ports ?? throw new ArgumentNullException(nameof(ports));
            _actionsFactory = actionsFactory;
        }

        public BatchInsertCancellationPolicy CancellationPolicy => BatchInsertCancellationPolicy.PreserveCompleted;

        public bool ReportsRejectionReasonInBenchmark => true;

        public string NewRowShape => _context?.NewRowShape ?? BatchInsertNewRowShape.NotNeeded;

        public void EnterRunScope(BatchInsertRunResult run, BatchInsertPreparedRun prepared)
        {
            var telemetry = _ports.Telemetry;
            var options = run.Request.Options;

            telemetry.T0 = telemetry.Stage.ElapsedMilliseconds;
            // 编号清理已经进入明确目标计划，因此「初始化」与「清理编号」之间不再有独立阶段。
            telemetry.T1 = telemetry.T0;

            // 避免嵌套 UndoRecord：只要本次有恢复边界，就由它统一覆盖结构、图片、描述与编号。
            if (options.NeedAutoNumbering && _ports.RecoverySession == null)
            {
                _numberingUndoSession = new NumberingUndoSession(new WordUndoRecordContext(_ports.App.Application));
                var undoSession = _numberingUndoSession;
                _ports.DeferCleanup(() => undoSession.Dispose());
            }

            var refreshInterval = _ports.Performance.GetOptimizedRefreshInterval(telemetry.TotalFiles);
            var statusBarUpdateInterval = _ports.Performance.GetStatusBarUpdateInterval(telemetry.TotalFiles);
            if (run.Request.IsFolderMode)
            {
                _memoryCleanInterval = refreshInterval * 10;
                _fullGcInterval = _memoryCleanInterval * 5;
            }

            _statusBarUpdateInterval = statusBarUpdateInterval;

            _ports.Performance.Enter();
        }

        public void ExitRunScope(BatchInsertRunResult run)
        {
            var telemetry = _ports.Telemetry;
            telemetry.T4 = telemetry.Stage.ElapsedMilliseconds;
            _executionTiming?.Dispose();
            if (_numberingUndoSession != null
                && !_numberingUndoSession.TryDispose(out var numberingEndError))
            {
                _numberingResult.RecordFailure("无法结束编号撤销记录：" + numberingEndError);
            }
        }

        public BatchInsertModeOutcome Execute(
            BatchInsertRunResult run,
            BatchInsertPreparedRun prepared,
            IBatchInsertWriteMarker writes)
        {
            var telemetry = _ports.Telemetry;

            // 基线序：高性能模式进入 → 进度窗显示 → 读起始编号 → 组装上下文。扫描必须早于组装、
            // 且在执行器 try 之外，读取失败才仍是「运行级错误 + 整次回滚」。
            _startNumber = BatchInsertNumberingStart.CalculateNextSequenceNumber(_ports.Table, _ports.Target, run.Request, prepared, out _startNumberSource);

            telemetry.T2 = telemetry.Stage.ElapsedMilliseconds;
            telemetry.T3 = telemetry.T2;
            _executionTiming = telemetry.Diagnostics.Measure("execution.total");
            _context = BuildContext(run, prepared);
            string boundaryError;
            // An empty Word custom record may Undo a previous user edit. Refuse read-only failures before marking any write.
            using (telemetry.Diagnostics.Measure("phase.capture_numbering_boundary"))
                if (!BatchInsertNumberingBoundary.TryCapture(_context, prepared.Plan, out boundaryError))
                    return BuildOutcome(false, boundaryError);
            var executor = new BatchInsertNormalExecutor(
                _actionsFactory != null ? _actionsFactory() : new WordBatchInsertNormalPlanActions(_ports.App, _ports.Progress, _ports.Escape));

            _context.AttachWriteMarker(writes);

            bool succeeded;
            string fatalFailureError;
            try
            {
                succeeded = executor.Execute(_context, prepared, out fatalFailureError);
            }
            catch (Exception ex)
            {
                // 历史口径：执行器异常先由错误分类器转成消息，致命性仍交给故障分类器按执行期计数判定。
                return BuildOutcome(false, InsertionErrorClassifier.Classify(ex));
            }

            return BuildOutcome(succeeded, fatalFailureError);
        }

        public void PresentResult(BatchInsertRunResult run, BatchInsertModeOutcome outcome)
        {
            var telemetry = _ports.Telemetry;
            var options = run.Request.Options;

            if (run.Status == BatchInsertRunStatus.RollbackFailed)
            {
                _ports.ShowCompletion(run.SuccessCount, run.FailureCount, telemetry.Stage.Elapsed.TotalSeconds);
                _ports.CloseProgress();
                _ports.ShowError("本次操作未能恢复到执行前状态，请手工检查文档：\n" + run.BenchmarkError);
                return;
            }

            if (run.Status == BatchInsertRunStatus.Rollbacked || run.Status == BatchInsertRunStatus.Error)
            {
                // 有恢复边界时文档已整次回滚；没有边界时只能提示错误本身。
                _ports.ShowCompletion(run.SuccessCount, run.FailureCount, telemetry.Stage.Elapsed.TotalSeconds);
                _ports.CloseProgress();
                _ports.ShowError(
                    (run.Status == BatchInsertRunStatus.Rollbacked
                        ? "本次操作未能完成，文档已恢复到执行前的状态。\n原因："
                        : "处理过程中发生错误: ")
                    + (run.ErrorMessage ?? "未知错误"));
                return;
            }

            telemetry.Freeze(); // 基线 :399-400：呈现之前停总表，基准日志的 total_seconds 不含结果对话框停留时间
            var seconds = telemetry.ElapsedTotalSeconds;
            var timeInfo = seconds >= 60
                ? string.Format("{0}分钟{1:F1}秒", (int)(seconds / 60), seconds % 60)
                : string.Format("{0:F1}秒", seconds);
            telemetry.T5 = telemetry.Stage.ElapsedMilliseconds;
            var timeDetail = _ports.Results.BuildTimeDetail(
                WordToolsRuntime.Logging.ShouldShowDetailedLog(),
                telemetry.T0,
                telemetry.T1,
                telemetry.T2,
                telemetry.T3,
                telemetry.T4,
                telemetry.T5,
                telemetry.SkippedClearNumbering,
                telemetry.Diagnostics);

            _ports.ShowCompletion(run.SuccessCount, run.FailureCount, seconds);
            _ports.CloseProgress();

            if (run.Cancelled)
            {
                _ports.ShowWarning(
                    string.Format("操作已取消。已插入 {0} 张图片。\n耗时: {1}", run.SuccessCount, timeInfo) + timeDetail);
            }
            else if (options.NeedAutoNumbering && _numberingResult.Failures.Count > 0)
            {
                run.Status = BatchInsertRunStatus.CompletedWithFailures;
                _ports.ShowNumberingResult(_numberingResult);
            }
            else if (InsertionSummaryFormatter.ShouldShowSummary(
                         run.FailureCount,
                         _context.MergedCellRows,
                         _context.OverwriteWarnings))
            {
                run.Status = run.FailureCount > 0
                    ? BatchInsertRunStatus.CompletedWithFailures
                    : BatchInsertRunStatus.CompletedWithWarnings;
                _ports.Results.ShowInsertionSummary(
                    run.SuccessCount,
                    run.FailureCount,
                    timeInfo,
                    timeDetail,
                    _context.FailedFiles,
                    _context.MergedCellRows,
                    _context.OverwriteWarnings);
            }
            else
            {
                _ports.ShowInformation(
                    string.Format("成功插入 {0} 张图片！\n耗时: {1}", run.SuccessCount, timeInfo) + timeDetail);
            }
        }

        private BatchInsertContext BuildContext(
            BatchInsertRunResult run,
            BatchInsertPreparedRun prepared)
        {
            var telemetry = _ports.Telemetry;

            var context = BatchInsertExecutorHelpers.NewBatchInsertContext(
                run.Request,
                _ports.Target,
                _ports.Table,
                prepared,
                telemetry,
                _ports.RecoverySession,
                _ports.App,
                _ports.Progress,
                _ports.Escape,
                run.Request.IsFolderMode ? "Folder" : "SelectedFiles",
                _numberingUndoSession,
                _numberingResult,
                _startNumber, _startNumberSource);

            // 以下五项是普通模式独有：接续模式不填分区字段与刷新间隔，也不参与跳过清理的审计。
            context.IsFirstSeqField = true;
            context.StatusBarUpdateInterval = _statusBarUpdateInterval;
            context.MemoryCleanInterval = _memoryCleanInterval;
            context.FullGcInterval = _fullGcInterval;
            // 审计字段与真实执行一致：是否跳过清理只能由计划给出，不能再靠执行期启发式。
            context.SkippedClearNumbering = prepared.Plan.NumberingCleanupTargets.Count == 0;
            telemetry.SkippedClearNumbering = context.SkippedClearNumbering;
            return context;
        }

        private BatchInsertModeOutcome BuildOutcome(bool succeeded, string error)
        {
            // 故障分类决定收尾语义：单文件失败只是可恢复，结构性/状态性失败才升级为整次回滚。
            var fatalFailure = _context != null
                && BatchInsertFailureClassifier.Classify(!succeeded, _context.FailCount)
                    == BatchInsertFailureKind.FatalStructureOrStateFailure;
            return BatchInsertModeOutcome.FromContext(_context, succeeded, fatalFailure, error);
        }
    }
}
