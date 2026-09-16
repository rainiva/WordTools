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
        private readonly BatchInsertExecutor _executor;
        private readonly IBatchInsertRiskConfirmationService _riskConfirmationService;
        private readonly BatchInsertExecutionPolicy _executionPolicy;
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
            BatchInsertExecutionPolicy executionPolicy = null)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _notificationService = notificationService;
            _riskConfirmationService = riskConfirmationService;
            // 缺省即最保守策略：不允许扩列、任何列数减少一律拒绝。
            _executionPolicy = executionPolicy ?? new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false);
            _escapeMonitor = new EscapeKeyMonitor(appContext);
            _perfController = new HighPerformanceModeController(appContext);
            _resultPresenter = new InsertionResultPresenter(notificationService, failureDetailsPresenter, appContext);
            _executor = new BatchInsertExecutor(_appContext, _progressReporter, _escapeMonitor);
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
                    RunContinuation(request, target, tbl, startRow, target.ColumnIndex, sw, sourcePath, ref benchmarkStatus, ref benchmarkError);
                    return;
                }

                // 普通模式的列策略保险（发布阻断修复计划 Task 0.2 Step 3）：
                // 必须在任何 AdjustTableColumns、固定列宽、编号清理或预分配之前生效。
                // 接续分支在上面已经返回：接续只按坐标写入、从不调整列数，
                // 因此对它套用「列数多于每行图片数即拒绝」会误伤合法的宽表接续。
                var columnAction = _executionPolicy.ResolveColumnAction(
                    tbl.Columns.Count,
                    options.ImagesPerRow);

                if (columnAction == BatchInsertColumnAction.RejectWouldDelete)
                {
                    benchmarkStatus = "Rejected";
                    benchmarkError = "COLUMN_REDUCTION_FORBIDDEN";
                    _notificationService?.ShowWarning(
                        string.Format(
                            "当前表格有 {0} 列，多于每行图片数 {1}。为避免删除多余列及其中内容，插件不会自动删除表格列，本次未执行。请新建列数匹配的表格后重试。",
                            tbl.Columns.Count,
                            options.ImagesPerRow),
                        "未修改文档");
                    return;
                }

                if (columnAction == BatchInsertColumnAction.RejectStrictMismatch)
                {
                    benchmarkStatus = "Rejected";
                    benchmarkError = "COLUMN_COUNT_MISMATCH";
                    _notificationService?.ShowWarning(
                        string.Format(
                            "当前表格有 {0} 列，每行图片数为 {1}。安全扩列功能尚未启用，本次未执行，也未修改文档。",
                            tbl.Columns.Count,
                            options.ImagesPerRow),
                        "未修改文档");
                    return;
                }

                if (options.NeedAutoNumbering)
                {
                    numberingUndoSession = new NumberingUndoSession(
                        new WordUndoRecordContext(_appContext.Application));
                }

                if (folderMode)
                {
                    TableService.AdjustTableColumns(tbl, options.ImagesPerRow);
                }

                if (!TableService.IsTableFixedColumnWidth(tbl))
                {
                    TableService.SetTableFixedColumnWidth(tbl);
                }

                if (!folderMode)
                {
                    TableService.AdjustTableColumns(tbl, options.ImagesPerRow);
                }

                t0 = sw.ElapsedMilliseconds;

                int currentRowCount = tbl.Rows.Count;
                bool needClearNumbering = false;
                if (startRow <= currentRowCount)
                {
                    try
                    {
                        Range checkRange = tbl.Cell(startRow, 1).Range;
                        checkRange.SetRange(checkRange.Start, checkRange.End - 1);
                        string text = (checkRange.Text ?? string.Empty)
                            .Replace("\r", string.Empty)
                            .Replace("\n", string.Empty)
                            .Replace("\a", string.Empty)
                            .Trim();
                        bool hasContent = !string.IsNullOrEmpty(text);
                        bool hasPictureMarker = text.IndexOf('\x01') >= 0;
                        needClearNumbering = hasContent || hasPictureMarker;
                    }
                    catch (Exception ex)
                    {
                        SafeIgnore(ex, "检测起始行内容失败，保守清理编号");
                        needClearNumbering = true;
                    }
                }

                if (needClearNumbering)
                {
                    var canClearNumbering = true;
                    if (options.NeedAutoNumbering && numberingUndoSession != null
                        && !numberingUndoSession.BeforeNumberingWrite(out var numberingStartError))
                    {
                        numberingResult.RecordFailure("无法开始编号撤销记录：" + numberingStartError);
                        canClearNumbering = false;
                    }

                    if (canClearNumbering)
                    {
                        TableNumberingService.ClearTableNumbering(tbl, startRow);
                    }
                }
                else
                {
                    skippedClear = true;
                }
                t1 = sw.ElapsedMilliseconds;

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

                if (folderMode)
                {
                    ImageService.PreAllocateRows(
                        tbl,
                        totalFiles,
                        options.ImagesPerRow,
                        options.NeedDescription,
                        _appContext.Application);
                    t3 = sw.ElapsedMilliseconds;
                }
                else
                {
                    t3 = t2;
                }

                executionContext = new BatchInsertContext(
                    request,
                    tbl,
                    target.Document,
                    runMode,
                    sourcePath,
                    totalFiles,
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
                executionContext.RowIndex = startRow;
                executionContext.CurrentNumber = currentNumber;
                executionContext.IsFirstSeqField = isFirstSeqField;
                executionContext.NumberAlignment = wdAlignment;
                executionContext.StatusBarUpdateInterval = _statusBarUpdateInterval;
                executionContext.MemoryCleanInterval = _memoryCleanInterval;
                executionContext.FullGcInterval = _fullGcInterval;
                executionContext.SkippedClearNumbering = skippedClear;
                _executor.Execute(executionContext);
                currentNumber = executionContext.CurrentNumber;
                t4 = sw.ElapsedMilliseconds;

                if (numberingUndoSession != null
                    && !numberingUndoSession.TryDispose(out var numberingEndError))
                {
                    numberingResult.RecordFailure("无法结束编号撤销记录：" + numberingEndError);
                }

                if (recoverySession != null)
                {
                    string recoveryEndError;
                    if (!recoverySession.TryComplete(
                        cancelled: _escapeMonitor.IsCancelled,
                        failed: false,
                        out recoveryEndError))
                    {
                        benchmarkStatus = "RollbackFailed";
                        benchmarkError = recoveryEndError;
                        _notificationService?.ShowError(
                            "本次操作未能恢复到执行前状态，请手工检查文档：\n" + recoveryEndError, "错误");
                        return;
                    }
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
                    SkippedClearNumbering = skippedClear,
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
            ref string benchmarkError)
        {
            var options = request.Options;
            var batchContext = new ImageInsertionBatchContext(new InsertionPerformanceDiagnostics());

            // 1) 文件有效性必须在计划之前完成：没有有效图片时不得产生任何写入。
            var failedFiles = new List<(string fileName, string errorReason)>();
            var validFiles = new List<string>();
            for (int g = 0; g < request.Groups.Count; g++)
            {
                var group = request.Groups[g];
                if (group?.Files == null || group.Files.Length == 0)
                {
                    continue;
                }

                validFiles.AddRange(FileService.BatchValidateImageFiles(group.Files, failedFiles));
            }

            if (validFiles.Count == 0)
            {
                benchmarkStatus = "Rejected";
                _notificationService?.ShowWarning(
                    "没有可用的图片文件，未做任何修改。", "提示");
                return;
            }

            // 2) 目标行（以及描述行）的只读快照。
            var rows = new List<TableRowSnapshot>();
            try
            {
                rows.Add(TableCellInspector.Inspect(table, targetRow, options.ImagesPerRow));
                if (options.NeedDescription)
                {
                    rows.Add(TableCellInspector.Inspect(table, targetRow + 1, options.ImagesPerRow));
                }
            }
            catch (Exception ex)
            {
                benchmarkStatus = "Rejected";
                benchmarkError = ex.Message;
                _notificationService?.ShowWarning(
                    "无法读取目标行状态，已停止且未做任何修改：" + ex.Message, "提示");
                return;
            }

            // 3) 纯计划；失败即拒绝，文档保持原样。
            var planningInput = new BatchInsertPlanningInput(
                options,
                target.Identity,
                rows,
                new[] { new BatchInsertPlanningGroup(string.Empty, validFiles, false) },
                tableUsesFixedColumnWidth: true,
                autoColumnExpansionValidated: false);

            var planResult = BatchInsertPlanner.CreatePlan(planningInput);
            if (!planResult.IsSuccess)
            {
                benchmarkStatus = "Rejected";
                benchmarkError = planResult.RejectionCode;
                _notificationService?.ShowWarning(planResult.Message, "提示");
                return;
            }

            var plan = planResult.Plan;

            // 4) 高风险结构变更必须经确认服务；服务缺失一律拒绝并保持文档不变。
            var riskSummary = BatchInsertRiskSummary.FromPlan(
                plan, targetRow, targetColumn, isContinuation: true, currentColumnCount: table.Columns.Count);
            if (riskSummary.RequiresConfirmation)
            {
                var confirmation = _riskConfirmationService;
                if (confirmation == null || !confirmation.Confirm(riskSummary))
                {
                    benchmarkStatus = "Rejected";
                    _notificationService?.ShowWarning(
                        "未确认表格结构变更，已停止且未做任何修改。", "提示");
                    return;
                }
            }

            // 5) 恢复会话：接续模式始终要求整次可恢复。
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

            var executionContext = new BatchInsertContext(
                request,
                table,
                target.Document,
                "SelectedFiles",
                sourcePath,
                validFiles.Count,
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
            executionContext.RowIndex = targetRow;
            executionContext.CurrentNumber = startNumber;
            executionContext.NumberAlignment = alignment;

            int precheckFailed = failedFiles.Count;
            executionContext.FailCount = precheckFailed;
            executionContext.FailedFiles.AddRange(failedFiles);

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
                succeeded = executor.Execute(executionContext, plan, out executionError);
            }
            catch (Exception ex)
            {
                succeeded = false;
                executionError = ex.Message;
            }

            bool cancelled = _escapeMonitor.IsCancelled;
            string completionError;
            if (!recoverySession.TryComplete(cancelled, failed: !succeeded, out completionError))
            {
                benchmarkStatus = "RollbackFailed";
                benchmarkError = completionError;
                _progressReporter?.ShowCompletion(0, 0, sw.Elapsed.TotalSeconds);
                _notificationService?.ShowError(
                    "本次接续未能恢复到执行前状态，请手工检查文档：\n" + completionError, "错误");
                return;
            }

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
    }
}
