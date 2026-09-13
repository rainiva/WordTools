using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.Numbering;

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
        private int _refreshInterval = 10;
        private int _memoryCleanInterval = 50;
        private int _saveInterval = 200;
        private int _fullGcInterval;
        private int _statusBarUpdateInterval = 1;

        internal BatchInsertRunCoordinator(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _notificationService = notificationService;
            _escapeMonitor = new EscapeKeyMonitor(appContext);
            _perfController = new HighPerformanceModeController(appContext);
            _resultPresenter = new InsertionResultPresenter(notificationService, failureDetailsPresenter, appContext);
            _executor = new BatchInsertExecutor(_appContext, _progressReporter, _escapeMonitor);
        }

        internal void RunFolder(
            string folderPath,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool removeFilenameNumberPrefix,
            bool includeRootImages,
            bool includeSubFolderImages,
            bool needAutoNumbering,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            var request = BatchInsertPreflight.CreateFolderRequest(
                folderPath,
                includeRootImages,
                includeSubFolderImages,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                removeFilenameNumberPrefix,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
            RunBatchInsert(request, "Folder", folderPath, true);
        }

        internal void RunSelected(
            string[] files,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool removeFilenameNumberPrefix,
            bool needAutoNumbering,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            if (files == null || files.Length == 0)
            {
                _notificationService?.ShowWarning("未选择任何图片文件！", "提示");
                return;
            }

            var request = BatchInsertPreflight.CreateSelectedRequest(
                files,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                removeFilenameNumberPrefix,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
            RunBatchInsert(
                request,
                "SelectedFiles",
                FileService.GetParentFolder(files[0]),
                false);
        }

        private void RunBatchInsert(
            BatchInsertRequest request,
            string runMode,
            string sourcePath,
            bool folderMode)
        {
            var stopwatch = Stopwatch.StartNew();
            var sw = Stopwatch.StartNew();
            long t0 = 0, t1 = 0, t2 = 0, t3 = 0, t4 = 0, t5 = 0;
            bool skippedClear = false;
            string benchmarkStatus = "Completed";
            string benchmarkError = null;
            _escapeMonitor.Reset();
            int totalFiles = CountFiles(request);
            var insertionDiagnostics = new InsertionPerformanceDiagnostics();
            var batchContext = new ImageInsertionBatchContext(insertionDiagnostics);
            DateTime startTime = DateTime.Now;
            Table tbl = null;
            int startRow = 0;
            NumberingUndoSession numberingUndoSession = null;
            var numberingResult = new NumberingOperationResult();
            BatchInsertContext executionContext = null;

            try
            {
                var selection = _appContext.Application.Selection;
                if (!TableService.IsSelectionInTable(selection))
                {
                    _notificationService?.ShowWarning("请先选中一个表格！", "提示");
                    return;
                }

                if (!TableService.IsSelectionInFirstColumn(selection))
                {
                    _notificationService?.ShowWarning("请将光标置于表格左侧单元格！", "提示");
                    return;
                }

                tbl = TableService.GetCurrentTable(selection);
                startRow = selection.Cells[1].RowIndex;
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

                if (request.NeedAutoNumbering)
                {
                    numberingUndoSession = new NumberingUndoSession(
                        new WordUndoRecordContext(_appContext.Application));
                }

                if (folderMode)
                {
                    TableService.AdjustTableColumns(tbl, 2);
                }

                if (!TableService.IsTableFixedColumnWidth(tbl))
                {
                    TableService.SetTableFixedColumnWidth(tbl);
                }

                if (!folderMode)
                {
                    TableService.AdjustTableColumns(tbl, 2);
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
                    if (request.NeedAutoNumbering && numberingUndoSession != null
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
                switch (request.NumberAlignment)
                {
                    case 1: wdAlignment = WdParagraphAlignment.wdAlignParagraphLeft; break;
                    case 3: wdAlignment = WdParagraphAlignment.wdAlignParagraphRight; break;
                    default: wdAlignment = WdParagraphAlignment.wdAlignParagraphCenter; break;
                }

                bool isFirstSeqField = true;
                int startNumber = 1;
                if (request.NeedAutoNumbering && startRow > 1)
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
                        2,
                        request.NeedDescription,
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
                    null,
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
                else if (request.NeedAutoNumbering && numberingResult.Failures.Count > 0)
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
                _notificationService?.ShowError(string.Format("处理过程中发生错误: {0}", ex.Message), "错误");
            }
            finally
            {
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
                    NeedDescription = request.NeedDescription,
                    UseFileNameAsDescription = request.UseFileNameAsDescription,
                    UseFolderNameAsDescription = request.UseFolderNameAsDescription,
                    AutoNumbering = request.NeedAutoNumbering,
                    NumberAlignment = request.NumberAlignment,
                    NumberPosition = request.NumberPosition,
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

        private static int CountFiles(BatchInsertRequest request)
        {
            int total = 0;
            if (request?.Groups == null)
            {
                return total;
            }

            foreach (var group in request.Groups)
            {
                total += group?.Files?.Length ?? 0;
            }

            return total;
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
