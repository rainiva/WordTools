using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.Numbering;

namespace WordTools.Services
{
    internal sealed class BatchInsertExecutor
    {
        private readonly IWordApplicationContext _appContext;
        private readonly IProgressReporter _progressReporter;
        private readonly EscapeKeyMonitor _escapeMonitor;
        private readonly BatchInsertMemoryManager _memoryManager;
        private readonly BatchInsertStatusReporter _statusReporter;
        private int _statusBarUpdateInterval = 1;
        private int _memoryCleanInterval = 50;
        private InsertionPerformanceDiagnostics _activeDiagnostics;

        internal BatchInsertExecutor(IWordApplicationContext appContext, IProgressReporter progressReporter, EscapeKeyMonitor escapeMonitor)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _escapeMonitor = escapeMonitor ?? throw new ArgumentNullException(nameof(escapeMonitor));
            _memoryManager = new BatchInsertMemoryManager(_appContext);
            _statusReporter = new BatchInsertStatusReporter(_progressReporter);
        }

        internal void Execute(BatchInsertContext context)
        {
            if (context == null)
            {
                return;
            }

            _statusBarUpdateInterval = context.StatusBarUpdateInterval;
            _memoryCleanInterval = context.MemoryCleanInterval;
            _activeDiagnostics = context.Diagnostics;
            _memoryManager.MemoryCleanInterval = _memoryCleanInterval;
            _memoryManager.FullGcInterval = context.FullGcInterval;

            int rowIndex = context.RowIndex;
            int processedCount = context.ProcessedCount;
            int successCount = context.SuccessCount;
            int failCount = context.FailCount;
            int currentNumber = context.CurrentNumber;
            bool isFirstSeqField = context.IsFirstSeqField;
            foreach (var group in context.Request.Groups)
            {
                if (group == null || group.Files == null || group.Files.Length == 0)
                {
                    continue;
                }

                if (_escapeMonitor.ShouldCancel(_progressReporter))
                {
                    break;
                }

                if (group.CreateTitleRow)
                {
                    TableService.CreateTitleRow(context.Table, ref rowIndex, group.Title);
                    context.BatchContext.ClearRowAvailability();
                }

                ProcessFileBatch(
                    group.Files, context.Table, ref rowIndex, context.Request.Options.MinHeight,
                    context.Request.Options.NeedDescription, context.Request.Options.UseFileNameAsDescription,
                    context.Request.Options.UseFolderNameAsDescription, context.Request.Options.RemoveFilenameNumberPrefix, group.Title,
                    ref processedCount, ref successCount, ref failCount, context.TotalFiles,
                    context.StartTime, context.Request.Options.NeedAutoNumbering, context.Request.Options.UseNativeNumbering,
                    context.NumberAlignment, context.Request.Options.NumberPosition, ref isFirstSeqField,
                    ref currentNumber, context.FailedFiles, context.MergedCellRows,
                    context.OverwriteWarnings, context.BatchContext, context.NumberingUndoSession,
                    context.NumberingResult);
                group.Files = null;
            }

            context.RowIndex = rowIndex;
            context.ProcessedCount = processedCount;
            context.SuccessCount = successCount;
            context.FailCount = failCount;
            context.CurrentNumber = currentNumber;
            context.IsFirstSeqField = isFirstSeqField;
            _activeDiagnostics = null;
        }
        private void ProcessFileBatch(string[] files, Table tbl, ref int rowIndex,
            float minHeight, bool needDescription, bool useFileNameAsDescription, bool useFolderNameAsDescription,
            bool removeNumberPrefix,
            string folderName,
            ref int processedCount, ref int successCount, ref int failCount,
            int totalFiles, DateTime startTime,
            bool needAutoNumbering, bool useNativeNumbering, WdParagraphAlignment numberAlignment, int numberPosition,
            ref bool isFirstSeqField, ref int currentNumber,
            List<(string fileName, string errorReason)> failedFiles = null,
            List<int> mergedCellRows = null,
            List<string> overwriteWarnings = null,
            ImageInsertionBatchContext batchContext = null,
            NumberingUndoSession numberingUndoSession = null,
            NumberingOperationResult numberingResult = null)
        {
            numberingResult = numberingResult ?? new NumberingOperationResult();
            var currentRowFiles = new List<string>();
            Document batchDocument = null;
            try { batchDocument = tbl.Range.Document; } catch (Exception ex) { BatchInsertExecutorHelpers.SafeIgnore(ex, "获取表格文档失败"); }

            // 性能优化：缓存行数，避免重复 COM 调用
            int cachedRowCount = tbl.Rows.Count;
            int imagesPlacedInCurrentRow = 0;

            // 性能优化：循环前预先调整列数
            TableService.AdjustTableColumns(tbl, 2);

            // 性能优化：批量预检文件，避免循环内重复磁盘 IO
            var validFiles = FileService.BatchValidateImageFiles(files, failedFiles);
            int precheckFailedCount = files.Length - validFiles.Count;
            failCount += precheckFailedCount;

            for (int i = 0; i < validFiles.Count; i++)
            {
                if (_escapeMonitor.ShouldCancel(_progressReporter)) break;

                string filePath = validFiles[i];
                string fileName = FileService.GetFileName(filePath);

                // 更新进度窗口
                if (processedCount % _statusBarUpdateInterval == 0)
                {
                    _statusReporter.Update(processedCount, totalFiles, fileName, startTime, _activeDiagnostics);
                    // 处理消息队列，确保进度窗口 UI 更新
                    _appContext.DoEvents();
                }

                try
                {
                    // 确保行存在（使用缓存行数优化）
                    if (rowIndex > cachedRowCount)
                    {
                        int rowCountBefore = cachedRowCount;
                        tbl.Rows.Add();
                        cachedRowCount = tbl.Rows.Count;
                        if (batchContext != null)
                        {
                            batchContext.ClearRowAvailability();
                        }
                        if (cachedRowCount <= rowCountBefore)
                        {
                            throw new InvalidOperationException("表格行添加失败");
                        }
                    }

                    int colIndex = imagesPlacedInCurrentRow == 0 ? 1 : 2;
                    ImageCellAvailability targetCellAvailability = ImageCellAvailability.Available;

                    // 列数保护：确保目标列存在
                    if (tbl.Columns.Count < colIndex)
                    {
                        TableService.AdjustTableColumns(tbl, 2);
                    }

                    if (imagesPlacedInCurrentRow == 0)
                    {
                        int foundRow;
                        if (TableService.FindNextSuitableImageRow(tbl, rowIndex, out foundRow, mergedCellRows, batchContext))
                        {
                            rowIndex = foundRow;
                        }
                        else
                        {
                            rowIndex = tbl.Rows.Count + 1;
                            tbl.Rows.Add();
                            cachedRowCount = tbl.Rows.Count;
                            TableService.AdjustTableColumns(tbl, 2);
                            if (batchContext != null)
                            {
                                batchContext.ClearRowAvailability();
                            }
                        }
                        colIndex = 1;
                        targetCellAvailability = TableService.GetCellAvailability(tbl, rowIndex, colIndex, batchContext);
                    }
                    else
                    {
                        var secondCellAvailability = TableService.GetCellAvailability(tbl, rowIndex, 2, batchContext);
                        if (secondCellAvailability == ImageCellAvailability.Merged)
                        {
                            BatchInsertExecutorHelpers.AddMergedRow(mergedCellRows, rowIndex);
                        }

                        if (!ImageRowPlanner.CanHostSingleImage(secondCellAvailability))
                        {
                            imagesPlacedInCurrentRow = 0;
                            currentRowFiles.Clear();
                            rowIndex++;
                            TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                            if (batchContext != null)
                            {
                                batchContext.ClearRowAvailability();
                            }

                            if (ImageRowPlanner.ShouldRetryCurrentImage(secondCellAvailability))
                            {
                                i--;
                                continue;
                            }

                            failCount++;
                            failedFiles?.Add((fileName, "当前行第二列不可用，已跳过该行以保持每行两张图片"));
                            processedCount++;
                            if (processedCount % _memoryCleanInterval == 0)
                            {
                                _memoryManager.MaybeCollect(processedCount);
                            }
                            continue;
                        }

                        targetCellAvailability = secondCellAvailability;
                    }

                    // 插入图片
                    string errorMsg;
                    bool inserted = ImageService.InsertImageFast(tbl.Cell(rowIndex, colIndex), filePath, out errorMsg, minHeight, batchContext);
                    if (inserted)
                    {
                        if (batchContext != null)
                        {
                            batchContext.ClearRowAvailability();
                        }

                        if (ImageRowPlanner.RequiresOverwriteWarning(targetCellAvailability))
                        {
                            BatchInsertExecutorHelpers.AddOverwriteWarning(overwriteWarnings, rowIndex, colIndex, targetCellAvailability);
                        }

                        successCount++;

                        if (useFileNameAsDescription)
                        {
                            currentRowFiles.Add(filePath);
                        }
                        else if (useFolderNameAsDescription)
                        {
                            string cleanedFolderName = System.Text.RegularExpressions.Regex.Replace(folderName, @"^\d+\s*[\.\-]?\s*", "");
                            currentRowFiles.Add(cleanedFolderName);
                        }

                        imagesPlacedInCurrentRow++;

                        if (imagesPlacedInCurrentRow == 2)
                        {
                            if (useFileNameAsDescription || useFolderNameAsDescription)
                            {
                                var descriptionWriteWatch = System.Diagnostics.Stopwatch.StartNew();
                                rowIndex++;
                                TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                                int descriptionRow = rowIndex;
                                bool descriptionsAreFilePaths = useFileNameAsDescription && !useFolderNameAsDescription;
                                TableService.InsertFileNameDescriptionRow(tbl, ref rowIndex, currentRowFiles.ToArray(), descriptionsAreFilePaths, removeNumberPrefix);
                                if (needAutoNumbering)
                                {
                                    BatchInsertExecutorHelpers.WriteDescriptionNumbering(
                                        tbl, descriptionRow, batchDocument, useNativeNumbering, numberAlignment,
                                        ref currentNumber, numberPosition, numberingUndoSession, numberingResult);
                                }
                                currentRowFiles.Clear();
                                descriptionWriteWatch.Stop();
                                if (batchContext != null)
                                {
                                    batchContext.Diagnostics.RecordDescriptionWrite(descriptionWriteWatch.ElapsedMilliseconds);
                                    batchContext.ClearRowAvailability();
                                }
                            }
                            else if (needDescription)
                            {
                                var descriptionWriteWatch = System.Diagnostics.Stopwatch.StartNew();
                                rowIndex++;
                                TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                                TableService.InsertDescriptionRow(tbl, ref rowIndex);
                                if (needAutoNumbering)
                                {
                                    BatchInsertExecutorHelpers.WriteDescriptionNumbering(
                                        tbl, rowIndex, batchDocument, useNativeNumbering, numberAlignment,
                                        ref currentNumber, numberPosition, numberingUndoSession, numberingResult);
                                }
                                rowIndex++;
                                TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                                descriptionWriteWatch.Stop();
                                if (batchContext != null)
                                {
                                    batchContext.Diagnostics.RecordDescriptionWrite(descriptionWriteWatch.ElapsedMilliseconds);
                                    batchContext.ClearRowAvailability();
                                }
                            }
                            else
                            {
                                rowIndex++;
                                TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                                if (batchContext != null)
                                {
                                    batchContext.ClearRowAvailability();
                                }
                            }

                            imagesPlacedInCurrentRow = 0;
                        }
                    }
                    else
                    {
                        failCount++;
                        failedFiles?.Add((fileName, errorMsg ?? "未知错误"));

                        if (imagesPlacedInCurrentRow == 1 && InsertionErrorClassifier.IsMergedCellError(errorMsg))
                        {
                            BatchInsertExecutorHelpers.AddMergedRow(mergedCellRows, rowIndex);
                            imagesPlacedInCurrentRow = 0;
                            currentRowFiles.Clear();
                            rowIndex++;
                            TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                            if (batchContext != null)
                            {
                                batchContext.ClearRowAvailability();
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    failCount++;
                    string classifiedError = InsertionErrorClassifier.Classify(ex);
                    failedFiles?.Add((fileName, classifiedError));

                    if (imagesPlacedInCurrentRow == 1 && InsertionErrorClassifier.IsMergedCellError(classifiedError))
                    {
                        BatchInsertExecutorHelpers.AddMergedRow(mergedCellRows, rowIndex);
                        imagesPlacedInCurrentRow = 0;
                        currentRowFiles.Clear();
                        rowIndex++;
                        TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                        if (batchContext != null)
                        {
                            batchContext.ClearRowAvailability();
                        }
                    }
                }

                processedCount++;

                // 定期清理内存
                if (processedCount % _memoryCleanInterval == 0)
                {
                    _memoryManager.MaybeCollect(processedCount);
                }
            }

            // 处理最后一行（如果最后一行仅有 1 张图片，需要填充空单元格）
            if (imagesPlacedInCurrentRow == 1)
            {
                TableService.FillEmptyCellsWithNA(tbl, rowIndex, 2, 2);
            }

            // 处理末尾的描述行
            if ((useFileNameAsDescription || useFolderNameAsDescription) && currentRowFiles.Count > 0)
            {
                var descriptionWriteWatch = System.Diagnostics.Stopwatch.StartNew();
                rowIndex++;
                TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                // 保存当前行号，因为 InsertFileNameDescriptionRow 会递增 rowIndex
                int descriptionRow = rowIndex;
                bool descriptionsAreFilePaths = useFileNameAsDescription && !useFolderNameAsDescription;
                TableService.InsertFileNameDescriptionRow(tbl, ref rowIndex, currentRowFiles.ToArray(), descriptionsAreFilePaths, removeNumberPrefix);
                // 内联编号，每列独立递增
                if (needAutoNumbering)
                {
                    BatchInsertExecutorHelpers.WriteDescriptionNumbering(
                        tbl, descriptionRow, batchDocument, useNativeNumbering, numberAlignment,
                        ref currentNumber, numberPosition, numberingUndoSession, numberingResult);
                }
                descriptionWriteWatch.Stop();
                if (batchContext != null)
                {
                    batchContext.Diagnostics.RecordDescriptionWrite(descriptionWriteWatch.ElapsedMilliseconds);
                    batchContext.ClearRowAvailability();
                }
            }
            else if (needDescription && imagesPlacedInCurrentRow > 0)
            {
                var descriptionWriteWatch = System.Diagnostics.Stopwatch.StartNew();
                rowIndex++;
                TableService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);
                TableService.InsertDescriptionRow(tbl, ref rowIndex);
                // 内联编号，每列独立递增
                if (needAutoNumbering)
                {
                    BatchInsertExecutorHelpers.WriteDescriptionNumbering(
                        tbl, rowIndex, batchDocument, useNativeNumbering, numberAlignment,
                        ref currentNumber, numberPosition, numberingUndoSession, numberingResult);
                }
                rowIndex++;
                descriptionWriteWatch.Stop();
                if (batchContext != null)
                {
                    batchContext.Diagnostics.RecordDescriptionWrite(descriptionWriteWatch.ElapsedMilliseconds);
                    batchContext.ClearRowAvailability();
                }
            }

            // 循环结束后统一调整列数（性能优化：避免每次 EnsureRowExists 都调用）
            TableService.AdjustTableColumns(tbl, 2);
        }
    }
}
