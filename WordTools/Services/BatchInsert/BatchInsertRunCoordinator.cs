using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图单次运行生命周期编排。
    /// </summary>
    internal sealed class BatchInsertRunCoordinator
    {
        private readonly IWordApplicationContext _appContext;
        private readonly IProgressReporter _progressReporter;
        private readonly INotificationService _notificationService;
        private readonly EscapeKeyMonitor _escapeMonitor;
        private readonly HighPerformanceModeController _perfController;
        private readonly InsertionResultPresenter _resultPresenter;
        private readonly IBatchInsertRiskConfirmationService _riskConfirmationService;
        private readonly BatchInsertExecutionPolicy _executionPolicy;
        private readonly IBatchInsertAuditSink _auditSink;
        private int _refreshInterval = 10;
        private int _memoryCleanInterval = 50;
        private int _saveInterval = 200;
        private int _fullGcInterval;
        private int _statusBarUpdateInterval = 1;

        internal BatchInsertRunCoordinator(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService,
            IBatchInsertRiskConfirmationService riskConfirmationService = null,
            BatchInsertExecutionPolicy executionPolicy = null,
            IBatchInsertAuditSink auditSink = null)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _notificationService = notificationService;
            _riskConfirmationService = riskConfirmationService;
            _auditSink = auditSink;
            // 缺省即最保守策略：列数只读判定、严格匹配、失败即停；没有可绕过的能力开关。
            _executionPolicy = executionPolicy ?? new BatchInsertExecutionPolicy();
            _escapeMonitor = new EscapeKeyMonitor(appContext);
            _perfController = new HighPerformanceModeController(appContext);
            _resultPresenter = new InsertionResultPresenter(notificationService, failureDetailsPresenter, appContext);
        }

        /// <summary>
        /// 唯一的批量插图执行入口；模式、来源路径和选项全部来自请求对象本身。
        /// </summary>
        internal void Run(BatchInsertRequest request)
        {
            Run(request, null);
        }

        /// <summary>
        /// 使用调用方已解析的目标执行。
        /// 用于「目标已捕获、全局 Selection 之后可能漂移」的场景；目标仍会在首次写入前复核。
        /// </summary>
        internal void Run(BatchInsertRequest request, BatchInsertTarget preResolvedTarget)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            RunBatchInsert(request, preResolvedTarget);
        }

        private void RunBatchInsert(BatchInsertRequest request, BatchInsertTarget preResolvedTarget)
        {
            var options = request.Options;
            bool folderMode = request.IsFolderMode;
            string runMode = folderMode ? "Folder" : "SelectedFiles";
            string sourcePath = request.SourcePath;

            if (!folderMode && request.CountFiles() == 0)
            {
                _notificationService?.ShowWarning("未选择任何图片文件！", "提示");
                return;
            }

            var stopwatch = Stopwatch.StartNew();
            var sw = Stopwatch.StartNew();
            long t0 = 0, t1 = 0, t2 = 0, t3 = 0, t4 = 0, t5 = 0;
            bool skippedClear = false;
            string benchmarkStatus = "Completed";
            string benchmarkError = null;
            _escapeMonitor.Reset();
            int totalFiles = request.CountFiles();
            var insertionDiagnostics = new InsertionPerformanceDiagnostics();
            var batchContext = new ImageInsertionBatchContext(insertionDiagnostics);
            DateTime startTime = DateTime.Now;
            Table tbl = null;
            int startRow = 0;
            BatchInsertTarget target = null;
            NumberingUndoSession numberingUndoSession = null;
            BatchInsertRecoverySession recoverySession = null;
            var numberingResult = new NumberingOperationResult();
            BatchInsertContext executionContext = null;
            // 审计状态由真实执行过程写入，收尾统一汇总成 BatchInsertRunAudit（Task 3.1）。
            var audit = new RunAuditState();

            try
            {
                target = preResolvedTarget;
                if (target == null)
                {
                    string resolveError;
                    if (!BatchInsertTargetResolver.TryResolve(
                        _appContext.Application, options, out target, out resolveError))
                    {
                        _notificationService?.ShowWarning(resolveError, "提示");
                        return;
                    }
                }

                tbl = target.Table;
                startRow = target.RowIndex;
                audit.ColumnsBefore = ReadColumnCount(tbl);
                if (totalFiles == 0)
                {
                    _notificationService?.ShowWarning("未找到任何图片文件！", "提示");
                    return;
                }

                if (totalFiles > 20)
                {
                    var confirmResult = _notificationService?.ShowQuestion(
                        string.Format("开始插入图片...\n\n提示：插入过程中可以按 ESC 键随时取消操作。\n\n共找到 {0} 张图片。", totalFiles),
                        "批量插图",
                        MessageBoxButtons.OKCancel,
                        MessageBoxIcon.Information) ?? DialogResult.OK;
                    if (confirmResult != DialogResult.OK)
                    {
                        _escapeMonitor.Cancel();
                        return;
                    }
                }

                // 写前复核：目标可能已被用户或其它加载项改变，此处之后才开始修改文档。
                string revalidateError;
                if (!BatchInsertTargetResolver.TryRevalidate(target, out revalidateError))
                {
                    _notificationService?.ShowWarning(revalidateError, "提示");
                    return;
                }

                if (options.ContinueFromCursor)
                {
                    // 接续模式与普通模式是两条独立策略：接续只按纯计划器的坐标写入，
                    // 不搜索「下一个可覆盖行」，不写新的 N/A，取消或异常整次回滚。
                    // 接续共享同一份诊断与上下文引用，benchmark 日志才能带上接续的
                    // 成功数、AddPicture 计数与 owned-row 恢复计数（Task 7）。
                    RunContinuation(request, target, tbl, startRow, target.ColumnIndex, sw, sourcePath, ref benchmarkStatus, ref benchmarkError, audit, insertionDiagnostics, ref executionContext);
                    return;
                }

                // 列形保险（发布阻断修复计划 Phase 6）已经并入共用的准备服务：
                // 文件校验 → 只读快照 → 列形三态判定 → 纯计划，全部发生在首次写入之前，
                // 普通与接续走同一条路径（Task 6.2 Step 3）。
                // 这里刻意不再单独读一次表格列数：重复实现会让「列形来源」出现第二个定义，
                // 而混合宽度表里 Table.Columns.Count 恰恰是不可靠的那个来源。
                //
                // 普通模式与接续模式共用准备服务（Task 1.2 Step 5）：
                // 结构动作（固定列宽、编号清理、行预分配、标题行）此后只能作为
                // 计划里的 PlannedTableMutation 被执行器消费，不再散落在协调器里。
                var preparationService = new BatchInsertPlanPreparationService(
                    new WordBatchInsertPlanPreparationSource(target));
                BatchInsertPreparedRun preparedRun;
                string prepareError;
                BatchInsertColumnAction columnAction;
                if (!preparationService.TryPrepare(
                    request, target.Identity, _executionPolicy, out preparedRun, out prepareError, out columnAction))
                {
                    audit.ColumnPolicy = MapColumnPolicy(columnAction);
                    benchmarkStatus = "Rejected";
                    benchmarkError = prepareError;
                    _notificationService?.ShowWarning(prepareError, "提示");
                    return;
                }

                audit.ColumnPolicy = MapColumnPolicy(columnAction);

                var plan = preparedRun.Plan;

                // 结构计划执行前确认（Task 1.3 Step 3）：必须发生在恢复会话和任何写入之前。
                // 插行会改变用户文档结构，因此只有明确确认过才允许继续。
                var riskSummary = BatchInsertRiskSummary.FromPlan(
                    plan,
                    startRow,
                    target.ColumnIndex,
                    isContinuation: false);
                if (riskSummary.RequiresConfirmation)
                {
                    audit.RiskConfirmationRequired = true;
                    var confirmation = _riskConfirmationService;
                    if (confirmation == null || !confirmation.Confirm(riskSummary))
                    {
                        audit.RiskConfirmationAccepted = false;
                        benchmarkStatus = "Rejected";
                        benchmarkError = "未确认表格结构变更";
                        _notificationService?.ShowWarning(
                            "未确认表格结构变更，已停止且未做任何修改。", "提示");
                        return;
                    }

                    audit.RiskConfirmationAccepted = true;
                }

                // 避免嵌套 UndoRecord（Task 1.3 Step 4）：
                // 只要计划包含结构动作或必须新增行，就由一个 Required 恢复会话统一覆盖
                // 结构、图片、描述与编号，这条路径不再创建编号撤销会话。
                var needsOperationRecovery = plan.HasStructureMutation
                    || plan.MaxTargetRow > tbl.Rows.Count;
                audit.RollbackRequired = needsOperationRecovery;
                if (needsOperationRecovery)
                {
                    recoverySession = new BatchInsertRecoverySession(
                        new WordOperationRecoveryContext(_appContext.Application),
                        BatchInsertRecoveryMode.Required,
                        BatchInsertCancellationPolicy.PreserveCompleted);
                    string recoveryStartError;
                    if (!recoverySession.TryBegin(out recoveryStartError))
                    {
                        benchmarkStatus = "Rejected";
                        benchmarkError = recoveryStartError;
                        _notificationService?.ShowWarning(
                            "无法开始撤销记录，已停止且未做任何修改：" + recoveryStartError, "提示");
                        return;
                    }
                }

                t0 = sw.ElapsedMilliseconds;
                // 编号清理已经进入计划（PlannedTableMutationKind.ClearNumbering），
                // 因此「初始化」与「清理编号」之间不再有独立的协调器阶段。
                t1 = t0;

                if (options.NeedAutoNumbering && !needsOperationRecovery)
                {
                    numberingUndoSession = new NumberingUndoSession(
                        new WordUndoRecordContext(_appContext.Application));
                }

                _refreshInterval = _perfController.GetOptimizedRefreshInterval(totalFiles);
                _statusBarUpdateInterval = _perfController.GetStatusBarUpdateInterval(totalFiles);
                if (folderMode)
                {
                    _memoryCleanInterval = _refreshInterval * 10;
                    _fullGcInterval = _memoryCleanInterval * 5;
                    _saveInterval = _refreshInterval * 20;
                }

                _perfController.Enter();
                _progressReporter?.Show();
                _appContext.DoEvents();

                WdParagraphAlignment wdAlignment;
                switch (options.NumberAlignment)
                {
                    case 1: wdAlignment = WdParagraphAlignment.wdAlignParagraphLeft; break;
                    case 3: wdAlignment = WdParagraphAlignment.wdAlignParagraphRight; break;
                    default: wdAlignment = WdParagraphAlignment.wdAlignParagraphCenter; break;
                }

                bool isFirstSeqField = true;
                int startNumber = 1;
                if (options.NeedAutoNumbering && startRow > 1)
                {
                    startNumber = TableNumberingService.CalculateNextSequenceNumber(tbl, startRow);
                }
                t2 = sw.ElapsedMilliseconds;
                int currentNumber = startNumber;

                // 行预分配已经进入计划（PreAllocateRows）；这里不再单独预热表格。
                t3 = t2;

                executionContext = new BatchInsertContext(
                    request,
                    tbl,
                    target.Document,
                    runMode,
                    sourcePath,
                    preparedRun.ValidFileCount,
                    startTime,
                    batchContext,
                    numberingUndoSession,
                    numberingResult,
                    insertionDiagnostics,
                    _appContext,
                    _progressReporter,
                    _escapeMonitor);
                executionContext.Target = target;
                executionContext.RecoverySession = recoverySession;
                // 行供给的列形恢复只允许以写前捕获的可信普通行为准（Task 7.2 Step 5）。
                executionContext.ColumnShape = preparedRun.ColumnShape;
                executionContext.RowIndex = startRow;
                executionContext.CurrentNumber = currentNumber;
                executionContext.IsFirstSeqField = isFirstSeqField;
                executionContext.NumberAlignment = wdAlignment;
                executionContext.StatusBarUpdateInterval = _statusBarUpdateInterval;
                executionContext.MemoryCleanInterval = _memoryCleanInterval;
                executionContext.FullGcInterval = _fullGcInterval;
                executionContext.SkippedClearNumbering =
                    !plan.HasMutation(PlannedTableMutationKind.ClearNumbering);
                // 审计字段与真实执行一致：是否跳过清理只能由计划给出，不能再靠执行期的启发式。
                skippedClear = executionContext.SkippedClearNumbering;
                executionContext.FailCount = preparedRun.InvalidFiles.Count;
                executionContext.FailedFiles.AddRange(preparedRun.InvalidFiles);

                var normalExecutor = new BatchInsertNormalExecutor(
                    new WordBatchInsertNormalPlanActions(_appContext, _progressReporter, _escapeMonitor));

                // 计划必然包含至少一张图片写入，因此在执行前把恢复会话标记为「已写入」，
                // 这样失败时才能整次 Undo（未标记时 TryRollback 只会结束记录）。
                recoverySession?.RecordWrite();
                // 从这里开始进入写入阶段：审计字段据此区分「拒绝」与「已尝试写入」。
                audit.WriteStarted = true;

                bool normalSucceeded;
                string normalFatalError;
                try
                {
                    normalSucceeded = normalExecutor.Execute(executionContext, preparedRun, out normalFatalError);
                }
                catch (Exception ex)
                {
                    normalSucceeded = false;
                    normalFatalError = InsertionErrorClassifier.Classify(ex);
                }

                currentNumber = executionContext.CurrentNumber;
                t4 = sw.ElapsedMilliseconds;

                if (numberingUndoSession != null
                    && !numberingUndoSession.TryDispose(out var numberingEndError))
                {
                    numberingResult.RecordFailure("无法结束编号撤销记录：" + numberingEndError);
                }

                // 故障分类决定收尾语义（Task 1.3 Step 2）：单文件失败只是 recoverable，
                // 只有结构性/状态性失败才升级为整次回滚。
                var failureKind = BatchInsertFailureClassifier.Classify(
                    !normalSucceeded, executionContext.FailCount);
                bool fatalFailure = failureKind == BatchInsertFailureKind.FatalStructureOrStateFailure;

                if (recoverySession != null)
                {
                    string recoveryEndError;
                    if (!recoverySession.TryComplete(
                        cancelled: _escapeMonitor.IsCancelled,
                        failed: fatalFailure,
                        out recoveryEndError))
                    {
                        audit.RollbackAttempted = recoverySession.RollbackAttempted;
                        audit.RollbackSucceeded = recoverySession.RollbackSucceeded;
                        benchmarkStatus = "RollbackFailed";
                        benchmarkError = recoveryEndError;
                        _progressReporter?.ShowCompletion(
                            executionContext.SuccessCount, executionContext.FailCount, sw.Elapsed.TotalSeconds);
                        CloseProgressForm();
                        _notificationService?.ShowError(
                            "本次操作未能恢复到执行前状态，请手工检查文档：\n" + recoveryEndError, "错误");
                        return;
                    }

                    audit.RollbackAttempted = recoverySession.RollbackAttempted;
                    audit.RollbackSucceeded = recoverySession.RollbackAttempted
                        ? (bool?)recoverySession.RollbackSucceeded
                        : null;
                }

                if (fatalFailure)
                {
                    // 有恢复会话时文档已整次回滚，结果必须清零，
                    // 否则收据会把「回滚前写入过」误读成「保留成功项」。
                    benchmarkStatus = recoverySession != null ? "Rollbacked" : "Error";
                    benchmarkError = normalFatalError;
                    if (recoverySession != null)
                    {
                        executionContext.SuccessCount = 0;
                        executionContext.FailCount = preparedRun.InvalidFiles.Count;
                    }

                    _progressReporter?.ShowCompletion(
                        executionContext.SuccessCount, executionContext.FailCount, sw.Elapsed.TotalSeconds);
                    CloseProgressForm();
                    _notificationService?.ShowError(
                        (recoverySession != null
                            ? "本次操作未能完成，文档已恢复到执行前的状态。\n原因："
                            : "处理过程中发生错误: ")
                        + (normalFatalError ?? "未知错误"),
                        "错误");
                    return;
                }

                stopwatch.Stop();
                double seconds = stopwatch.Elapsed.TotalSeconds;
                string timeInfo = seconds >= 60
                    ? string.Format("{0}分钟{1:F1}秒", (int)(seconds / 60), seconds % 60)
                    : string.Format("{0:F1}秒", seconds);
                t5 = sw.ElapsedMilliseconds;
                bool showDetailedLog = LoggingOptionsStateController.ShouldShowDetailedLog(
                    ConfigService.GetDetailedLoggingEnabled());
                string timeDetail = _resultPresenter.BuildTimeDetail(
                    showDetailedLog,
                    t0,
                    t1,
                    t2,
                    t3,
                    t4,
                    t5,
                    skippedClear,
                    insertionDiagnostics);

                _progressReporter?.ShowCompletion(executionContext.SuccessCount, executionContext.FailCount, seconds);
                CloseProgressForm();

                if (_escapeMonitor.IsCancelled)
                {
                    benchmarkStatus = "Cancelled";
                    _notificationService?.ShowWarning(
                         string.Format("操作已取消。已插入 {0} 张图片。\n耗时: {1}", executionContext.SuccessCount, timeInfo) + timeDetail,
                        "提示");
                }
                else if (options.NeedAutoNumbering && numberingResult.Failures.Count > 0)
                {
                    benchmarkStatus = "CompletedWithFailures";
                    NumberingResultNotifier.Show(_notificationService, numberingResult);
                }
                else if (InsertionSummaryFormatter.ShouldShowSummary(
                     executionContext.FailCount,
                     executionContext.MergedCellRows,
                     executionContext.OverwriteWarnings))
                {
                    benchmarkStatus = executionContext.FailCount > 0 ? "CompletedWithFailures" : "CompletedWithWarnings";
                    _resultPresenter.ShowInsertionSummary(
                         executionContext.SuccessCount,
                         executionContext.FailCount,
                         timeInfo,
                         timeDetail,
                         executionContext.FailedFiles,
                         executionContext.MergedCellRows,
                         executionContext.OverwriteWarnings);
                }
                else
                {
                    _notificationService?.ShowInformation(
                         string.Format("成功插入 {0} 张图片！\n耗时: {1}", executionContext.SuccessCount, timeInfo) + timeDetail,
                        "完成");
                }
            }
            catch (Exception ex)
            {
                benchmarkStatus = "Error";
                benchmarkError = ex.Message;

                // 接续模式发生非取消异常时必须整次恢复到执行前；恢复失败是发布阻断级错误。
                if (recoverySession != null)
                {
                    string rollbackError;
                    if (!recoverySession.TryComplete(cancelled: false, failed: true, out rollbackError))
                    {
                        benchmarkStatus = "RollbackFailed";
                        benchmarkError = rollbackError;
                        _notificationService?.ShowError(
                            "处理过程中发生错误，且未能恢复到执行前状态，请手工检查文档：\n"
                            + ex.Message + "\n" + rollbackError, "错误");
                        return;
                    }
                }

                _notificationService?.ShowError(string.Format("处理过程中发生错误: {0}", ex.Message), "错误");
            }
            finally
            {
                // 兜底：任何未结束的恢复记录都在此收口，避免把 Word 的 UndoRecord 留在打开状态。
                recoverySession?.Dispose();

                if (recoverySession != null && !audit.RollbackAttempted)
                {
                    audit.RollbackAttempted = recoverySession.RollbackAttempted;
                    audit.RollbackSucceeded = recoverySession.RollbackAttempted
                        ? (bool?)recoverySession.RollbackSucceeded
                        : null;
                }

                // 新增行列形处置由执行器在真正插行时写入；这里把它带进审计结论。
                if (executionContext != null && !string.IsNullOrEmpty(executionContext.NewRowShape))
                {
                    audit.NewRowShape = executionContext.NewRowShape;
                }

                RecordRunAudit(audit, tbl);

                if (_escapeMonitor.IsCancelled)
                {
                    benchmarkStatus = "Cancelled";
                }

                if (stopwatch.IsRunning)
                {
                    stopwatch.Stop();
                }

                if (t4 == 0) t4 = sw.ElapsedMilliseconds;
                if (t5 == 0) t5 = sw.ElapsedMilliseconds;

                _perfController.Exit();
                try
                {
                    for (int i = 0; i < 10; i++)
                    {
                        _appContext.DoEvents();
                        System.Threading.Thread.Sleep(10);
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "等待 Word 完成消息处理失败"); }

                try
                {
                    if (_appContext.Application.ActiveDocument.ActiveWindow.View.ShowFieldCodes)
                    {
                        _appContext.Application.ActiveDocument.ActiveWindow.View.ShowFieldCodes = false;
                        _appContext.DoEvents();
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "隐藏域代码失败"); }

                CloseProgressForm();
                _appContext.Application.StatusBar = string.Empty;
                _resultPresenter.TryWriteBenchmarkLog(new BenchmarkLogEntry
                {
                    RunMode = runMode,
                    Status = benchmarkStatus,
                    SourcePath = sourcePath,
                    TotalFiles = totalFiles,
                    ProcessedCount = executionContext?.ProcessedCount ?? 0,
                    SuccessCount = executionContext?.SuccessCount ?? 0,
                    FailCount = executionContext?.FailCount ?? 0,
                    MergedCellCount = executionContext?.MergedCellRows.Count ?? 0,
                    Cancelled = _escapeMonitor.IsCancelled,
                    NeedDescription = options.NeedDescription,
                    UseFileNameAsDescription = options.UseFileNameAsDescription,
                    UseFolderNameAsDescription = options.UseFolderNameAsDescription,
                    AutoNumbering = options.NeedAutoNumbering,
                    NumberAlignment = options.NumberAlignment,
                    NumberPosition = options.NumberPosition,
                    TotalSeconds = stopwatch.Elapsed.TotalSeconds,
                    InitializeMs = t0,
                    ClearNumberingMs = t1 >= t0 ? t1 - t0 : (long?)null,
                    CalculateStartNumberMs = t2 >= t1 ? t2 - t1 : (long?)null,
                    PreAllocateRowsMs = t3 >= t2 ? t3 - t2 : (long?)null,
                    InsertImagesMs = t4 >= t3 ? t4 - t3 : (long?)null,
                    WrapUpMs = t5 >= t4 ? t5 - t4 : (long?)null,
                    CellAvailabilityMs = insertionDiagnostics.CellAvailabilityMs,
                    CellAvailabilityCount = insertionDiagnostics.CellAvailabilityCount,
                    FloatingShapeLookupMs = insertionDiagnostics.FloatingShapeLookupMs,
                    FloatingShapeLookupCount = insertionDiagnostics.FloatingShapeLookupCount,
                    OverwriteClearMs = insertionDiagnostics.OverwriteClearMs,
                    OverwriteClearCount = insertionDiagnostics.OverwriteClearCount,
                    AddPictureMs = insertionDiagnostics.AddPictureMs,
                    AddPictureCount = insertionDiagnostics.AddPictureCount,
                    CellValidationMs = insertionDiagnostics.CellValidationMs,
                    CellValidationCount = insertionDiagnostics.CellValidationCount,
                    PictureSizingMs = insertionDiagnostics.PictureSizingMs,
                    PictureSizingCount = insertionDiagnostics.PictureSizingCount,
                    ProgressUiMs = insertionDiagnostics.ProgressUiMs,
                    ProgressUiCount = insertionDiagnostics.ProgressUiCount,
                    DescriptionWriteMs = insertionDiagnostics.DescriptionWriteMs,
                    DescriptionWriteCount = insertionDiagnostics.DescriptionWriteCount,
                    ColumnAddCount = insertionDiagnostics.ColumnAddCount,
                    ImagesPerRow = options.ImagesPerRow,
                    ColumnPolicy = audit.ColumnPolicy,
                    SkippedClearNumbering = skippedClear,
                    InsertedOwnedRowCount = executionContext?.InsertedOwnedRowCount ?? 0,
                    NormalizedOwnedRowCount = executionContext?.NormalizedOwnedRowCount ?? 0,
                    ErrorMessage = benchmarkError
                });

                numberingUndoSession?.Dispose();
            }
        }

        /// <summary>
        /// 接续模式执行链。顺序固定为：
        /// 文件有效性校验 → 读取目标行快照 → 纯计划 → 风险确认 → 建立恢复会话
        /// → 按计划执行 → 提交；取消或任一步失败则整次回滚。
        ///
        /// 注意：所有失败都必须发生在恢复会话建立之前或触发回滚，
        /// 不存在「已经写了一半但只提示一下」的路径。
        /// </summary>
        private void RunContinuation(
            BatchInsertRequest request,
            BatchInsertTarget target,
            Table table,
            int targetRow,
            int targetColumn,
            Stopwatch sw,
            string sourcePath,
            ref string benchmarkStatus,
            ref string benchmarkError,
            RunAuditState audit,
            InsertionPerformanceDiagnostics sharedDiagnostics,
            ref BatchInsertContext executionContext)
        {
            var options = request.Options;
            var batchContext = new ImageInsertionBatchContext(sharedDiagnostics);

            // 接续不修改列宽，但列形仍然必须严格校验：否则切换模式就能绕过新边界
            // （计划 G2-01）。校验由共用的准备服务在 Planner 之前完成。
            audit.ColumnsBefore = ReadColumnCount(table);

            // 1)-3) 文件校验 → 只读快照 → 列形判定 → 纯计划，统一走准备服务（Task 1.1 / 6.2）：
            // 准备阶段没有任何写方法可用，因此「计划之前不改文档」由类型保证。
            var preparationService = new BatchInsertPlanPreparationService(
                new WordBatchInsertPlanPreparationSource(target));
            BatchInsertPreparedRun preparedRun;
            string prepareError;
            BatchInsertColumnAction columnAction;
            if (!preparationService.TryPrepare(
                request, target.Identity, _executionPolicy, out preparedRun, out prepareError, out columnAction))
            {
                audit.ColumnPolicy = MapColumnPolicy(columnAction);
                benchmarkStatus = "Rejected";
                benchmarkError = prepareError;
                _notificationService?.ShowWarning(prepareError, "提示");
                return;
            }

            audit.ColumnPolicy = MapColumnPolicy(columnAction);

            var plan = preparedRun.Plan;

            // 4) 高风险结构变更必须经确认服务；服务缺失一律拒绝并保持文档不变。
            var riskSummary = BatchInsertRiskSummary.FromPlan(
                plan, targetRow, targetColumn, isContinuation: true);
            if (riskSummary.RequiresConfirmation)
            {
                audit.RiskConfirmationRequired = true;
                var confirmation = _riskConfirmationService;
                if (confirmation == null || !confirmation.Confirm(riskSummary))
                {
                    audit.RiskConfirmationAccepted = false;
                    benchmarkStatus = "Rejected";
                    _notificationService?.ShowWarning(
                        "未确认表格结构变更，已停止且未做任何修改。", "提示");
                    return;
                }

                audit.RiskConfirmationAccepted = true;
            }

            // 5) 恢复会话：接续模式始终要求整次可恢复。
            audit.RollbackRequired = true;
            var recoverySession = new BatchInsertRecoverySession(
                new WordOperationRecoveryContext(_appContext.Application),
                BatchInsertRecoveryMode.Required);
            string recoveryStartError;
            if (!recoverySession.TryBegin(out recoveryStartError))
            {
                benchmarkStatus = "Rejected";
                _notificationService?.ShowWarning(
                    "无法开始撤销记录，已停止且未做任何修改：" + recoveryStartError, "提示");
                return;
            }

            int startNumber = 1;
            if (options.NeedAutoNumbering && targetRow > 1)
            {
                startNumber = TableNumberingService.CalculateNextSequenceNumber(table, targetRow);
            }

            WdParagraphAlignment alignment;
            switch (options.NumberAlignment)
            {
                case 1: alignment = WdParagraphAlignment.wdAlignParagraphLeft; break;
                case 3: alignment = WdParagraphAlignment.wdAlignParagraphRight; break;
                default: alignment = WdParagraphAlignment.wdAlignParagraphCenter; break;
            }

            executionContext = new BatchInsertContext(
                request,
                table,
                target.Document,
                "SelectedFiles",
                sourcePath,
                preparedRun.ValidFileCount,
                DateTime.Now,
                batchContext,
                null,
                new NumberingOperationResult(),
                batchContext.Diagnostics,
                _appContext,
                _progressReporter,
                _escapeMonitor);
            executionContext.Target = target;
            executionContext.RecoverySession = recoverySession;
            // 接续的新行同样按「光标所在普通图片行」的列形建立（Task 7.2 Step 4）。
            executionContext.ColumnShape = preparedRun.ColumnShape;
            executionContext.RowIndex = targetRow;
            executionContext.CurrentNumber = startNumber;
            executionContext.NumberAlignment = alignment;

            int precheckFailed = preparedRun.InvalidFiles.Count;
            executionContext.FailCount = precheckFailed;
            executionContext.FailedFiles.AddRange(preparedRun.InvalidFiles);

            var executor = new BatchInsertContinuationExecutor(
                _appContext, _progressReporter, _escapeMonitor);

            // 与普通模式一致：接续也必须驱动进度上报，否则进度窗口与自动化结果口径不一致。
            _progressReporter?.Show();
            _appContext.DoEvents();

            string executionError;
            bool succeeded;
            try
            {
                recoverySession.RecordWrite();
                audit.WriteStarted = true;
                succeeded = executor.Execute(executionContext, plan, out executionError);
            }
            catch (Exception ex)
            {
                succeeded = false;
                executionError = ex.Message;
            }

            bool cancelled = _escapeMonitor.IsCancelled;
            string completionError;
            // 新增行列形处置由执行器在真正插行时写入；接续路径在这里带进审计结论，
            // 与普通模式走同一条上报（否则收据会把接续的新行恢复记成 not-needed）。
            if (!string.IsNullOrEmpty(executionContext.NewRowShape))
            {
                audit.NewRowShape = executionContext.NewRowShape;
            }

            if (!recoverySession.TryComplete(cancelled, failed: !succeeded, out completionError))
            {
                audit.RollbackAttempted = recoverySession.RollbackAttempted;
                audit.RollbackSucceeded = recoverySession.RollbackSucceeded;
                benchmarkStatus = "RollbackFailed";
                benchmarkError = completionError;
                _progressReporter?.ShowCompletion(0, 0, sw.Elapsed.TotalSeconds);
                _notificationService?.ShowError(
                    "本次接续未能恢复到执行前状态，请手工检查文档：\n" + completionError, "错误");
                return;
            }

            audit.RollbackAttempted = recoverySession.RollbackAttempted;
            audit.RollbackSucceeded = recoverySession.RollbackAttempted
                ? (bool?)recoverySession.RollbackSucceeded
                : null;
            recoverySession.Dispose();

            if (!succeeded)
            {
                // 已经整次回滚，文档与执行前一致：因此本次既没有成功项，也没有留下失败项。
                // 进度口径必须反映这一点，否则收据会把「回滚前插入过」误读成「保留成功项」。
                executionContext.SuccessCount = 0;
                executionContext.FailCount = precheckFailed;
                _progressReporter?.ShowCompletion(0, precheckFailed, sw.Elapsed.TotalSeconds);

                benchmarkStatus = cancelled ? "Cancelled" : "Rollbacked";
                benchmarkError = executionError;
                _notificationService?.ShowWarning(
                    (cancelled ? "已取消本次接续。" : "本次接续失败。")
                    + "文档已恢复到执行前的状态。\n原因：" + (executionError ?? "未知错误"),
                    "提示");
                return;
            }

            _progressReporter?.ShowCompletion(
                executionContext.SuccessCount, executionContext.FailCount, sw.Elapsed.TotalSeconds);

            benchmarkStatus = executionContext.FailCount > 0 ? "CompletedWithFailures" : "Completed";
            string message = string.Format(
                "接续完成：成功 {0} 张，失败 {1} 张，新增 {2} 个图片行、{3} 个描述行。\n耗时: {4:F1}秒",
                executionContext.SuccessCount,
                executionContext.FailCount,
                plan.InsertedImageRowCount,
                plan.InsertedDescriptionRowCount,
                sw.Elapsed.TotalSeconds);

            if (executionContext.FailCount > 0)
            {
                _resultPresenter.ShowInsertionSummary(
                    executionContext.SuccessCount,
                    executionContext.FailCount,
                    string.Format("{0:F1}秒", sw.Elapsed.TotalSeconds),
                    string.Empty,
                    executionContext.FailedFiles,
                    executionContext.MergedCellRows,
                    executionContext.OverwriteWarnings);
            }
            else
            {
                _notificationService?.ShowInformation(message, "完成");
            }
        }

        private void CloseProgressForm()
        {
            try
            {
                _progressReporter?.Close();
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "关闭进度窗口失败");
            }
        }

        private static void SafeIgnore(Exception ex, string context)
        {
            Debug.WriteLine($"{context}: {ex.Message}");
        }

        /// <summary>
        /// 单次运行的审计状态累加器。字段由真实执行路径写入，
        /// 收尾时统一换算成 <see cref="BatchInsertRunAudit"/>。
        /// </summary>
        private sealed class RunAuditState
        {
            internal string ColumnPolicy = BatchInsertColumnPolicy.ExactMatch;
            internal int ColumnsBefore;
            internal bool RiskConfirmationRequired;
            internal bool? RiskConfirmationAccepted;
            internal bool RollbackRequired;
            internal bool RollbackAttempted;
            internal bool? RollbackSucceeded;
            internal bool WriteStarted;
            internal string NewRowShape = BatchInsertNewRowShape.NotNeeded;
        }

        private static int ReadColumnCount(Table table)
        {
            if (table == null)
            {
                return 0;
            }

            try
            {
                return table.Columns.Count;
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "读取表格列数失败");
                return 0;
            }
        }

        /// <summary>
        /// 列形动作到审计字段的映射。拒绝路径同样要写出真实策略，
        /// 否则收据无法区分「精确匹配」与两种拒绝。
        /// </summary>
        private static string MapColumnPolicy(BatchInsertColumnAction columnAction)
        {
            switch (columnAction)
            {
                case BatchInsertColumnAction.RejectMismatch:
                    return BatchInsertColumnPolicy.RejectMismatch;
                case BatchInsertColumnAction.RejectUndetermined:
                    return BatchInsertColumnPolicy.RejectUndetermined;
                default:
                    return BatchInsertColumnPolicy.ExactMatch;
            }
        }

        /// <summary>
        /// 汇总审计结论。允许 sink 为空（生产默认不需要），也允许表格已不可用
        /// （此时列数回落到审计状态里的已知值，结构变化按 false 处理）。
        /// </summary>
        private void RecordRunAudit(RunAuditState audit, Table table)
        {
            if (_auditSink == null || audit == null)
            {
                return;
            }

            var columnsAfter = ReadColumnCount(table);
            if (columnsAfter <= 0)
            {
                columnsAfter = audit.ColumnsBefore;
            }

            // 「已恢复的新行列形又被回滚撤销」是对外可审计的独立结论：
            // 只有确实执行过恢复、又确实回滚成功时才记 rolled-back；
            // 其余情况原样上报执行期记录的处置（not-needed / inherited-match /
            // normalized-owned-row / rejected）。
            var newRowShape = audit.NewRowShape;
            if (string.Equals(newRowShape, BatchInsertNewRowShape.NormalizedOwnedRow, StringComparison.Ordinal)
                && audit.RollbackAttempted
                && audit.RollbackSucceeded == true)
            {
                newRowShape = BatchInsertNewRowShape.RolledBack;
            }

            _auditSink.Record(new BatchInsertRunAudit(
                audit.ColumnPolicy,
                audit.ColumnsBefore,
                columnsAfter,
                columnsAfter != audit.ColumnsBefore,
                audit.RiskConfirmationRequired,
                audit.RiskConfirmationAccepted,
                audit.RollbackRequired,
                audit.RollbackAttempted,
                audit.RollbackSucceeded,
                audit.WriteStarted,
                newRowShape));
        }
    }
}
