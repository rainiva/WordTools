using System;
using System.Collections.Generic;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.Numbering;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 唯一运行生命周期（<see cref="BatchInsertRunSession"/>）的 COM 侧适配器（V2 Task 10）。
    ///
    /// 所有权：目标解析与复核、写前准备、风险摘要与确认、恢复边界、进度窗、提示、
    /// 审计落盘与收尾（高性能模式退出、消息泵、域代码、基准日志）——全部只在这里接触 Word。
    /// 模式差异一律不进入本类；本类也不决定任何时序，时序由会话唯一持有。
    ///
    /// 生命周期：一次运行一个实例。所有 per-run 字段随运行创建、随运行结束失效，
    /// 因此不存在「上一次运行的表格引用被下一次读到」的串扰面。
    /// </summary>
    internal sealed class WordBatchInsertRunPorts : IBatchInsertRunPorts
    {
        /// <summary>超过该图片数量时先做一次开工确认（历史口径，非新策略）。</summary>
        private const int BulkStartConfirmationThreshold = 20;

        private readonly IWordApplicationContext _appContext;
        private readonly IProgressReporter _progressReporter;
        private readonly INotificationService _notificationService;
        private readonly IBatchInsertRiskConfirmationService _riskConfirmationService;
        private readonly BatchInsertExecutionPolicy _executionPolicy;
        private readonly IBatchInsertAuditSink _auditSink;
        private readonly EscapeKeyMonitor _escapeMonitor;
        private readonly HighPerformanceModeController _perfController;
        private readonly InsertionResultPresenter _resultPresenter;

        /// <summary>
        /// 模式在 EnterRunScope 登记的运行期资源释放动作。基准日志落盘后才执行，
        /// 与历史 finally 的位置一致（提前释放会改变撤销记录的边界）。
        /// </summary>
        private readonly List<Action> _deferredCleanup = new List<Action>();

        private BatchInsertTarget _target;
        private Table _table;
        private BatchInsertRecoverySession _recoverySession;

        /// <summary>
        /// 历史口径：两条「一张图都没有」的提示发生在计时与 finally 之前，既不写审计也不写基准日志。
        /// 收敛后仍由该标记保持原样，避免把「什么都没发生」记成一次被拒绝的运行。
        /// </summary>
        private bool _runStarted;

        internal WordBatchInsertRunPorts(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService,
            IBatchInsertRiskConfirmationService riskConfirmationService,
            BatchInsertExecutionPolicy executionPolicy,
            IBatchInsertAuditSink auditSink)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _notificationService = notificationService;
            _riskConfirmationService = riskConfirmationService;
            _auditSink = auditSink;
            // 缺省即最保守策略：列数只读判定、严格匹配、失败即停；没有可绕过的能力开关。
            _executionPolicy = executionPolicy ?? new BatchInsertExecutionPolicy();
            _escapeMonitor = new EscapeKeyMonitor(_appContext);
            _perfController = new HighPerformanceModeController(_appContext);
            _resultPresenter = new InsertionResultPresenter(notificationService, failureDetailsPresenter, _appContext);
        }

        internal BatchInsertRunTelemetry Telemetry { get; private set; }

        internal BatchInsertTarget Target => _target;

        internal Table Table => _table;

        internal BatchInsertRecoverySession RecoverySession => _recoverySession;

        internal IWordApplicationContext App => _appContext;

        internal IProgressReporter Progress => _progressReporter;

        internal InsertionResultPresenter Results => _resultPresenter;

        internal EscapeKeyMonitor Escape => _escapeMonitor;

        internal HighPerformanceModeController Performance => _perfController;

        internal void DeferCleanup(Action release)
        {
            _deferredCleanup.Add(release ?? throw new ArgumentNullException(nameof(release)));
        }

        public bool TryAcquireTarget(
            BatchInsertRequest request,
            BatchInsertTarget preResolvedTarget,
            out BatchInsertTarget target,
            out string rejection,
            out bool notify)
        {
            target = null;
            rejection = null;
            notify = true;

            var totalFiles = request.CountFiles();
            if (!request.IsFolderMode && totalFiles == 0)
            {
                rejection = "未选择任何图片文件！";
                return false;
            }

            _escapeMonitor.Reset();
            var diagnostics = new InsertionPerformanceDiagnostics();
            Telemetry = new BatchInsertRunTelemetry(diagnostics)
            {
                TotalFiles = totalFiles,
                StartTime = DateTime.Now,
            };
            _runStarted = true;

            _target = preResolvedTarget;
            if (_target == null
                && !BatchInsertTargetResolver.TryResolve(_appContext.Application, request.Options, out _target, out rejection))
            {
                return false;
            }

            _table = _target.Table;
            target = _target;

            if (Telemetry.TotalFiles == 0)
            {
                rejection = "未找到任何图片文件！";
                return false;
            }

            if (Telemetry.TotalFiles > BulkStartConfirmationThreshold)
            {
                var answer = _notificationService?.ShowQuestion(
                    string.Format("开始插入图片...\n\n提示：插入过程中可以按 ESC 键随时取消操作。\n\n共找到 {0} 张图片。", Telemetry.TotalFiles),
                    "批量插图",
                    MessageBoxButtons.OKCancel,
                    MessageBoxIcon.Information) ?? DialogResult.OK;
                if (answer != DialogResult.OK)
                {
                    // 历史行为：否决开工确认是「静默退出 + 记为取消」，既不弹提示也不写原因。
                    _escapeMonitor.Cancel();
                    notify = false;
                    rejection = null;
                    return false;
                }
            }

            // 写前复核：目标可能已被用户或其它加载项改变，此处之后才开始修改文档。
            if (!BatchInsertTargetResolver.TryRevalidate(_target, out rejection))
            {
                return false;
            }

            return true;
        }

        public int ReadTargetColumnCount()
        {
            if (_table == null)
            {
                return 0;
            }

            try
            {
                return _table.Columns.Count;
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "读取表格列数失败");
                return 0;
            }
        }

        public bool TryPrepare(
            BatchInsertRequest request,
            BatchInsertTarget target,
            out BatchInsertPreparedRun prepared,
            out string error,
            out BatchInsertColumnAction columnAction)
        {
            // 准备阶段没有写方法可用：「计划之前不改文档」由类型保证。
            // 刻意不再单独读一次表格列数——重复实现会让「列形来源」出现第二个定义。
            var preparationService = new BatchInsertPlanPreparationService(
                new WordBatchInsertPlanPreparationSource(target));
            return preparationService.TryPrepare(
                request, target.Identity, _executionPolicy, out prepared, out error, out columnAction);
        }

        public BatchInsertRiskSummary DescribeRisk(
            BatchInsertPreparedRun prepared,
            BatchInsertTarget target,
            bool isContinuation)
        {
            return BatchInsertRiskSummary.FromPlan(
                prepared.Plan,
                target.RowIndex,
                target.ColumnIndex,
                isContinuation);
        }

        public bool ConfirmRisk(BatchInsertRiskSummary riskSummary)
        {
            // 确认服务缺失一律拒绝：插行会改变用户文档结构，只有明确确认过才允许继续。
            return _riskConfirmationService != null && _riskConfirmationService.Confirm(riskSummary);
        }

        public bool RecoveryNeededByPlan(BatchInsertPreparedRun prepared, BatchInsertTarget target)
        {
            var plan = prepared.Plan;
            // COM 属性只取一次：条件链里重复读 Rows.Count 既慢又可能在两读之间被改。
            var existingRows = target.Table.Rows.Count;
            return plan.HasStructureMutation || plan.MaxTargetRow > existingRows;
        }

        public bool TryBeginRecovery(
            BatchInsertCancellationPolicy cancellationPolicy,
            out IBatchInsertRecoveryScope recovery,
            out string error)
        {
            recovery = null;
            var session = new BatchInsertRecoverySession(
                new WordOperationRecoveryContext(_appContext.Application),
                BatchInsertRecoveryMode.Required,
                cancellationPolicy);
            if (!session.TryBegin(out error))
            {
                // 未开始的会话同样要释放，与历史 finally 的兜底 Dispose 等价。
                session.Dispose();
                return false;
            }

            _recoverySession = session;
            recovery = session;
            return true;
        }

        public bool IsCancelled => _escapeMonitor.IsCancelled;

        public void ShowProgress()
        {
            _progressReporter?.Show();
            _appContext.DoEvents();
        }

        public void ShowCompletion(int successCount, int failureCount, double elapsedSeconds)
        {
            _progressReporter?.ShowCompletion(successCount, failureCount, elapsedSeconds);
        }

        public void CloseProgress()
        {
            try
            {
                _progressReporter?.Close();
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "关闭进度窗口失败");
            }
        }

        public void ShowWarning(string message) => _notificationService?.ShowWarning(message, "提示");

        public void ShowInformation(string message) => _notificationService?.ShowInformation(message, "完成");

        public void ShowNumberingResult(NumberingOperationResult result) => NumberingResultNotifier.Show(_notificationService, result);

        public void ShowError(string message) => _notificationService?.ShowError(message, "错误");

        public void RecordAudit(BatchInsertRunAudit audit)
        {
            if (!_runStarted || _auditSink == null)
            {
                return;
            }

            _auditSink.Record(audit);
        }

        public void CompleteRun(BatchInsertRunResult result)
        {
            if (!_runStarted)
            {
                return;
            }

            Telemetry.Freeze(); // 停表点必须在这里（与基线 finally 同位）：收尾的消息泵与关进度窗不计入 total_seconds
            // 恢复会话的兜底 Dispose 由会话在审计之前完成（位置与历史 finally 一致）。
            _perfController.Exit();
            try
            {
                for (int i = 0; i < 10; i++)
                {
                    _appContext.DoEvents();
                    Thread.Sleep(10);
                }
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "等待 Word 完成消息处理失败");
            }

            try
            {
                if (_appContext.Application.ActiveDocument.ActiveWindow.View.ShowFieldCodes)
                {
                    _appContext.Application.ActiveDocument.ActiveWindow.View.ShowFieldCodes = false;
                    _appContext.DoEvents();
                }
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "隐藏域代码失败");
            }

            CloseProgress();
            _appContext.Application.StatusBar = string.Empty;
            WriteBenchmarkLog(result);

            foreach (var release in _deferredCleanup)
            {
                try
                {
                    release();
                }
                catch (Exception ex)
                {
                    BatchInsertExecutorHelpers.SafeIgnore(ex, "释放运行期资源失败");
                }
            }
        }

        /// <summary>
        /// 基准日志：一次运行恰好一条。计时字段原样沿用历史表达式，
        /// 但停表与「未落值按当前阶段耗时补写」都发生在 <see cref="CompleteRun"/> 的开头
        /// （与历史 finally 同一位置），因此这里只读已冻结的值。
        /// </summary>
        private void WriteBenchmarkLog(BatchInsertRunResult result)
        {
            var options = result.Request.Options;
            var telemetry = Telemetry;
            var diagnostics = telemetry.Diagnostics;
            var t0 = telemetry.T0;
            var t1 = telemetry.T1;
            var t2 = telemetry.T2;
            var t3 = telemetry.T3;
            var t4 = telemetry.T4;
            var t5 = telemetry.T5;

            _resultPresenter.TryWriteBenchmarkLog(new BenchmarkLogEntry
            {
                RunMode = result.Request.IsFolderMode ? "Folder" : "SelectedFiles",
                Status = result.Status,
                SourcePath = result.Request.SourcePath,
                TotalFiles = telemetry.TotalFiles,
                ProcessedCount = result.ProcessedCount,
                SuccessCount = result.SuccessCount,
                FailCount = result.FailureCount,
                MergedCellCount = result.MergedCellCount,
                Cancelled = _escapeMonitor.IsCancelled,
                NeedDescription = options.NeedDescription,
                UseFileNameAsDescription = options.UseFileNameAsDescription,
                UseFolderNameAsDescription = options.UseFolderNameAsDescription,
                AutoNumbering = options.NeedAutoNumbering,
                NumberAlignment = options.NumberAlignment,
                NumberPosition = options.NumberPosition,
                TotalSeconds = telemetry.ElapsedTotalSeconds,
                InitializeMs = t0,
                ClearNumberingMs = t1 >= t0 ? t1 - t0 : (long?)null,
                CalculateStartNumberMs = t2 >= t1 ? t2 - t1 : (long?)null,
                PreAllocateRowsMs = t3 >= t2 ? t3 - t2 : (long?)null,
                InsertImagesMs = t4 >= t3 ? t4 - t3 : (long?)null,
                WrapUpMs = t5 >= t4 ? t5 - t4 : (long?)null,
                CellAvailabilityMs = diagnostics.CellAvailabilityMs,
                CellAvailabilityCount = diagnostics.CellAvailabilityCount,
                FloatingShapeLookupMs = diagnostics.FloatingShapeLookupMs,
                FloatingShapeLookupCount = diagnostics.FloatingShapeLookupCount,
                OverwriteClearMs = diagnostics.OverwriteClearMs,
                OverwriteClearCount = diagnostics.OverwriteClearCount,
                AddPictureMs = diagnostics.AddPictureMs,
                AddPictureCount = diagnostics.AddPictureCount,
                CellValidationMs = diagnostics.CellValidationMs,
                CellValidationCount = diagnostics.CellValidationCount,
                PictureSizingMs = diagnostics.PictureSizingMs,
                PictureSizingCount = diagnostics.PictureSizingCount,
                ProgressUiMs = diagnostics.ProgressUiMs,
                ProgressUiCount = diagnostics.ProgressUiCount,
                DescriptionWriteMs = diagnostics.DescriptionWriteMs,
                DescriptionWriteCount = diagnostics.DescriptionWriteCount,
                ColumnAddCount = diagnostics.ColumnAddCount,
                ImagesPerRow = options.ImagesPerRow,
                ColumnPolicy = result.Audit?.ColumnPolicy ?? BatchInsertColumnPolicy.ExactMatch,
                SkippedClearNumbering = telemetry.SkippedClearNumbering,
                InsertedOwnedRowCount = result.InsertedOwnedRowCount,
                NormalizedOwnedRowCount = result.NormalizedOwnedRowCount,
                ErrorMessage = result.BenchmarkError
            });
        }
    }
}
