using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
using WordTools.Services.Images;

namespace WordTools.Services
{
    /// <summary>
    /// <see cref="IBatchInsertNormalPlanActions"/> 的唯一 COM 实现（发布阻断修复计划 Task 1.2）。
    ///
    /// 约束：
    /// - 不搜索「下一个可覆盖行」：每个目标坐标都来自计划；
    /// - 不修改既有表格列数：计划里根本不存在「加列」动作，列数不匹配在写前就被拒绝；
    /// - 行供给由「计划最大行号」推导，属于计划动作的延伸，不是执行期搜索；
    /// - 单文件插图失败只记入失败列表并继续；结构/坐标/后置条件失败一律 fatal。
    ///
    /// 该类型依赖 Office interop 与表格服务，因此单独成文件，不进入纯策略测试工程。
    /// </summary>
    internal sealed class WordBatchInsertNormalPlanActions : IBatchInsertNormalPlanActions
    {
        private readonly IWordApplicationContext _appContext;
        private readonly IProgressReporter _progressReporter;
        private readonly EscapeKeyMonitor _escapeMonitor;
        private readonly BatchInsertMemoryManager _memoryManager;
        private readonly BatchInsertStatusReporter _statusReporter;
        private readonly IWordImageCellWriter _imageWriter;

        private int _statusBarUpdateInterval = 1;
        private int _memoryCleanInterval = 50;
        private InsertionPerformanceDiagnostics _activeDiagnostics;

        /// <summary>计划内的图片写入失败数（不含文件预检失败），用于后置条件核对。</summary>
        private int _plannedImageFailures;

        internal WordBatchInsertNormalPlanActions(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            EscapeKeyMonitor escapeMonitor,
            IWordImageCellWriter imageWriter = null)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _escapeMonitor = escapeMonitor ?? throw new ArgumentNullException(nameof(escapeMonitor));
            _imageWriter = imageWriter ?? WordImageCellWriter.Instance;
            _memoryManager = new BatchInsertMemoryManager(_appContext);
            _statusReporter = new BatchInsertStatusReporter(_progressReporter);
        }

        // ------------------------------------------------------------ 结构

        public bool ExecuteStructure(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            Configure(context);
            var table = context.Table;
            var options = context.Request.Options;
            context.ImageExecution.Initialize(plan);
            if (context.NumberingBoundary == null)
            { error = "写前编号保护边界未捕获。"; return false; }

            for (var index = 0; index < plan.TableMutations.Count; index++)
            {
                var mutation = plan.TableMutations[index];
                switch (mutation.Kind)
                {
                    case PlannedTableMutationKind.FixColumnWidth:
                        if (table.AllowAutoFit)
                        {
                            context.RecordWrite();
                            table.AllowAutoFit = false;
                        }
                        if (!TableSelectionReader.IsTableFixedColumnWidth(table))
                        {
                            error = "无法将表格切换为固定列宽，已停止以避免后续布局漂移。";
                            return false;
                        }

                        break;

                    case PlannedTableMutationKind.ClearNumbering:
                        // Compatibility plans are still accepted, but ownership comes exclusively from explicit roles.
                        break;

                    case PlannedTableMutationKind.PreAllocateRows:
                    case PlannedTableMutationKind.CreateTitleRow:
                        // 行供给与标题行写在 EnsurePlannedRows / WriteTitleRows 里统一完成，
                        // 原因：行数必须一次算清（计划最大行号），标题行还要与请求分组配对。
                        break;
                }
            }

            if (!EnsurePlannedRows(context, plan, out error))
            {
                return false;
            }

            if (!BatchInsertNumberingBoundary.TryCleanup(context, plan, true, out error, context.RecordWrite)
                || !WriteTitleRows(context, plan, out error))
            {
                return false;
            }

            context.BatchContext.ClearRowAvailability();
            return true;
        }

        /// <summary>
        /// 行供给：把表格扩到「计划用到的最大行号」。
        /// 这是普通模式下唯一允许的自动加行路径，行号来自计划坐标而不是执行期搜索；
        /// 已存在的行不增不减，因此不会移动下游内容。
        ///
        /// 新增行必须一次调用内完成「插入 + 列形恢复」（Task 7.2）：追加到已合并标题之后时
        /// Word 会让新行继承那个合并形状，只有把所有权收在同一次调用里才能既修好它、
        /// 又不可能碰到操作开始前就存在的行。
        /// </summary>
        private static bool EnsurePlannedRows(
            BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            var table = context.Table;
            var required = plan.MaxTargetRow;
            if (required < 1)
            {
                return true;
            }

            int before;
            try
            {
                before = table.Rows.Count;
            }
            catch (Exception ex)
            {
                error = "无法读取表格行数：" + ex.Message;
                return false;
            }

            if (before >= required)
            {
                return true;
            }

            InsertedRowShapeResult result;
            if (!TableStructureService.TryInsertRowsWithShape(
                table,
                before + 1,
                required - before,
                context.ColumnShape,
                out result, context.RecordWrite))
            {
                context.NewRowShape = BatchInsertNewRowShape.Rejected;
                error = result != null ? result.Message : "无法按计划扩展表格行数。";
                return false;
            }

            context.NewRowShape = result.Disposition == InsertedRowShapeDisposition.NormalizedOwnedRow
                ? BatchInsertNewRowShape.NormalizedOwnedRow
                : BatchInsertNewRowShape.InheritedMatch;
            // 计数只来自真实插行结果的 OwnedRowIndices，绝不从 NewRowShape 字符串反推。
            context.InsertedOwnedRowCount += result.OwnedRowIndices.Count;
            foreach (int row in result.OwnedRowIndices) context.OwnedRowIndices.Add(row);
            if (result.Disposition == InsertedRowShapeDisposition.NormalizedOwnedRow)
            {
                context.NormalizedOwnedRowCount += result.OwnedRowIndices.Count;
            }

            return true;
        }

        /// <summary>
        /// 标题行：计划只携带坐标，标题文本按「请求中 CreateTitleRow 的分组顺序」配对，
        /// 与计划器的生成顺序完全一致（两边都跳过没有文件的分组）。
        /// </summary>
        private static bool WriteTitleRows(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            var groups = context.Request.Groups;
            var table = context.Table;
            var groupCursor = 0;

            for (var index = 0; index < plan.TableMutations.Count; index++)
            {
                var mutation = plan.TableMutations[index];
                if (mutation.Kind != PlannedTableMutationKind.CreateTitleRow)
                {
                    continue;
                }

                string title = null;
                while (groupCursor < groups.Count)
                {
                    var group = groups[groupCursor++];
                    if (group == null || group.Files == null || group.Files.Length == 0 || !group.CreateTitleRow)
                    {
                        continue;
                    }

                    title = group.Title;
                    break;
                }

                if (title == null)
                {
                    error = "计划中的标题行没有可配对的分组，已停止以避免写出错误标题。";
                    return false;
                }

                var rowIndex = mutation.RowIndex;
                if (!TableDescriptionWriter.TryCreateTitleRow(table, ref rowIndex, title,
                    context.Request.Options.ImagesPerRow, out error, context.RecordWrite)) return false;
                if (!TableNumberingService.TryRemoveListNumberingFromCell(table.Cell(mutation.RowIndex, 1), out error, context.RecordWrite)) return false;

                // 标题行必须正好落在计划坐标上：CreateTitleRow 在目标行非空时会自行挪行，
                // 那意味着计划坐标已经失效，此时必须 fatal 而不是继续写。
                if (rowIndex != mutation.RowIndex + 1)
                {
                    error = string.Format(
                        "第 {0} 行标题行未落在计划坐标上（执行后指向第 {1} 行），已停止。",
                        mutation.RowIndex,
                        rowIndex);
                    return false;
                }

                string written;
                try
                {
                    written = TableCellInspector.CleanCellText(table.Cell(mutation.RowIndex, 1).Range.Text);
                }
                catch (Exception ex)
                {
                    error = string.Format("无法复核第 {0} 行标题行：{1}", mutation.RowIndex, ex.Message);
                    return false;
                }

                if (!string.Equals(written, TableCellInspector.CleanCellText(title), StringComparison.Ordinal))
                {
                    error = string.Format(
                        "第 {0} 行标题写入后置条件不满足：期望 [{1}]，实际 [{2}]。",
                        mutation.RowIndex,
                        title,
                        written);
                    return false;
                }
            }

            return true;
        }

        // ------------------------------------------------------------ 目标格准备

        public bool PrepareTargets(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            Configure(context);
            var table = context.Table;
            if (!BatchInsertNumberingBoundary.TryCleanup(context, plan, false, out error, context.RecordWrite)) return false;

            for (var index = 0; index < plan.Images.Count; index++)
            {
                var placement = plan.Images[index];
                var snapshot = TableCellInspector.InspectCell(table, placement.RowIndex, placement.ColumnIndex);
                if (snapshot.IsProtectedObject)
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列在计划后变为受保护内容（{2}），已停止以避免覆盖用户内容。",
                        placement.RowIndex,
                        placement.ColumnIndex,
                        snapshot.Kind);
                    return false;
                }

                Cell cell;
                try
                {
                    cell = table.Cell(placement.RowIndex, placement.ColumnIndex);
                }
                catch (Exception ex)
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列无法访问：{2}", placement.RowIndex, placement.ColumnIndex, ex.Message);
                    return false;
                }

                if (!TryPreparePlannedTargetCell(cell, snapshot, context.RecordWrite))
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列无法按计划清理（当前为 {2}），已停止以避免覆盖内容。",
                        placement.RowIndex,
                        placement.ColumnIndex,
                        snapshot.Kind);
                    return false;
                }

                string numberingError;
                if (!TableNumberingService.TryRemoveNumberingFromImageCell(cell, out numberingError, context.RecordWrite))
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列无法清除图片格继承的编号：{2}",
                        placement.RowIndex,
                        placement.ColumnIndex,
                        numberingError ?? "未知错误");
                    return false;
                }

                if (snapshot.HasImage)
                {
                    BatchInsertExecutorHelpers.AddOverwriteWarning(
                        context.OverwriteWarnings,
                        placement.RowIndex,
                        placement.ColumnIndex,
                        ImageCellAvailability.OverwriteImage);
                }
                else if (snapshot.Kind == TableCellContentKind.Text
                    || snapshot.Kind == TableCellContentKind.Field
                    || snapshot.IsPureNaPlaceholder)
                {
                    BatchInsertExecutorHelpers.AddOverwriteWarning(
                        context.OverwriteWarnings,
                        placement.RowIndex,
                        placement.ColumnIndex,
                        ImageCellAvailability.OverwriteText);
                }
            }

            return true;
        }

        /// <summary>
        /// 普通模式允许覆盖已有文本与图片；计划没有域来源证明时拒绝任何域和受保护对象。
        ///
        /// 纯文本 N/A 占位在这里按「可覆盖内容」处理，而不是按接续模式的「专用占位清理」处理：
        /// 上一轮奇数张图片会在行尾留下 N/A，用户在同一行再次插入时必须仍能覆盖它，
        /// 否则普通插入会因为自己上一轮写下的占位而失败。
        /// </summary>
        private static bool TryPreparePlannedTargetCell(Cell cell, TableCellSnapshot snapshot, Action beforeMutation)
        {
            string text, error;
            if (!BatchInsertNumberingBoundary.TryValidateTargetCell(cell, PlannedNumberingCellRole.Image, out text, out error)) return false;
            return snapshot.IsPureNaPlaceholder
                ? WordTools.Services.Numbering.TableCellReplacementService.PrepareCellForReplacement(
                    cell, snapshot, allowNaPlaceholder: true, allowLegacyOverwrite: true, beforeMutation: beforeMutation)
                : WordTools.Services.Numbering.TableCellReplacementService.PrepareCellForReplacement(
                    cell, snapshot, allowNaPlaceholder: false, allowLegacyOverwrite: true, beforeMutation: beforeMutation);
        }

        // ------------------------------------------------------------ 图片

        public void ExecuteImages(BatchInsertContext context, BatchInsertPlan plan)
        {
            Configure(context);
            _plannedImageFailures = 0;

            var table = context.Table;
            var options = context.Request.Options;

            for (var index = 0; index < plan.Images.Count; index++)
            {
                if (_escapeMonitor.ShouldCancel(_progressReporter))
                {
                    // 普通模式取消语义是 PreserveCompleted：已经写入的图片与结构变化全部保留。
                    context.ImageExecution.CancelPending();
                    break;
                }

                var placement = plan.Images[index];
                var fileName = FileService.GetFileName(placement.FilePath);

                if (_statusBarUpdateInterval > 0
                    && context.ProcessedCount % _statusBarUpdateInterval == 0)
                {
                    _statusReporter.Update(
                        context.ProcessedCount, context.TotalFiles, fileName, context.StartTime, _activeDiagnostics);
                    _appContext.DoEvents();
                }

                var inserted = false;
                string insertError = null;
                string guardText, guardError;
                if (!BatchInsertNumberingBoundary.TryValidateTargetCell(table.Cell(placement.RowIndex, placement.ColumnIndex),
                    PlannedNumberingCellRole.Image, out guardText, out guardError))
                    throw new InvalidOperationException(guardError);
                try
                {
                    inserted = _imageWriter.InsertImageFast(
                        table.Cell(placement.RowIndex, placement.ColumnIndex),
                        placement.FilePath,
                        out insertError,
                        options.MinHeight,
                        context.BatchContext);
                }
                catch (Exception ex)
                {
                    insertError = InsertionErrorClassifier.Classify(ex);
                }

                context.ImageExecution.Complete(placement, inserted);
                if (inserted)
                {
                    context.BatchContext.ClearRowAvailability();
                    context.SuccessCount++;
                    context.RowIndex = placement.RowIndex;
                }
                else
                {
                    // RecoverableFileFailure：单文件失败不触发整批回滚，记录后继续下一张。
                    _plannedImageFailures++;
                    context.FailCount++;
                    context.FailedFiles.Add((fileName, insertError ?? "未知错误"));
                }

                context.ProcessedCount++;
                if (_memoryCleanInterval > 0 && context.ProcessedCount % _memoryCleanInterval == 0)
                {
                    _memoryManager.MaybeCollect(context.ProcessedCount);
                }
            }

            context.RowIndex = Math.Max(context.RowIndex, plan.MaxTargetRow);
            context.BatchContext.ClearRowAvailability();
        }

        // ------------------------------------------------------------ 描述 / 编号 / N/A

        public bool WriteDescriptions(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            Configure(context);
            if (plan.Descriptions.Count == 0)
            {
                return true;
            }

            var table = context.Table;
            var watch = Stopwatch.StartNew();
            for (var index = 0; index < plan.Descriptions.Count; index++)
            {
                var write = plan.Descriptions[index];
                if (!context.ImageExecution.ShouldWriteDescription(write.RowIndex, write.ColumnIndex)) continue;
                try
                {
                    var cell = table.Cell(write.RowIndex, write.ColumnIndex);
                    string originalText;
                    if (!BatchInsertNumberingBoundary.TryValidateTargetCell(cell, PlannedNumberingCellRole.Description, out originalText, out error)) return false;
                    var range = cell.Range;
                    context.RecordWrite();
                    range.Text = write.Value;
                    cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                    cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                }
                catch (Exception ex)
                {
                    error = string.Format(
                        "写入第 {0} 行第 {1} 列描述失败：{2}", write.RowIndex, write.ColumnIndex, ex.Message);
                    return false;
                }
            }

            watch.Stop();
            context.Diagnostics.RecordDescriptionWrite(watch.ElapsedMilliseconds);
            context.BatchContext.ClearRowAvailability();
            return true;
        }

        public bool WriteNumbering(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            Configure(context);
            if (plan.Numberings.Count == 0)
            {
                return true;
            }

            var table = context.Table;
            var options = context.Request.Options;
            Document document = null;
            try
            {
                document = table.Range.Document;
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "获取表格文档失败");
            }

            var undoSessionNeeded = options.NeedAutoNumbering && context.NumberingUndoSession != null;
            var undoReady = false;
            string undoStartError = null;
            if (undoSessionNeeded)
            {
                undoReady = context.NumberingUndoSession.BeforeNumberingWrite(out undoStartError);
            }

            for (var index = 0; index < plan.Numberings.Count; index++)
            {
                var write = plan.Numberings[index];
                if (!context.ImageExecution.ShouldWriteDescription(write.RowIndex, write.ColumnIndex)) continue;
                if (undoSessionNeeded && !undoReady)
                {
                    context.NumberingResult.RecordFailure(string.Format(
                        "第 {0} 行第 {1} 列：无法开始编号撤销记录：{2}",
                        write.RowIndex,
                        write.ColumnIndex,
                        undoStartError ?? "未知错误"));
                    error = string.Format("R{0}C{1}: 无法开始编号撤销记录：{2}", write.RowIndex, write.ColumnIndex, undoStartError);
                    return false;
                }

                string numberingError;
                if (!BatchInsertPlannedNumbering.ApplyPlannedCellNumbering(
                    table,
                    write.RowIndex,
                    write.ColumnIndex,
                    document,
                    options.UseNativeNumbering,
                    context.NumberAlignment,
                    context.CurrentNumber,
                    options.NumberPosition,
                    BatchInsertPlannedNumbering.GetPlannedDescription(plan, write.RowIndex, write.ColumnIndex),
                    out numberingError, context.RecordWrite))
                {
                    context.NumberingResult.RecordFailure(string.Format(
                        "第 {0} 行第 {1} 列：{2}",
                        write.RowIndex,
                        write.ColumnIndex,
                        numberingError ?? "插入编号失败"));
                    error = string.Format("R{0}C{1}: {2}", write.RowIndex, write.ColumnIndex, numberingError);
                    return false;
                }
                else
                {
                    context.NumberingResult.RecordSuccess();
                }

                context.CurrentNumber++;
            }

            return true;
        }

        public bool WriteNaPlaceholders(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            Configure(context);
            if (plan.NaWrites.Count == 0)
            {
                return true;
            }

            var table = context.Table;
            for (var index = 0; index < plan.NaWrites.Count; index++)
            {
                var write = plan.NaWrites[index];
                if (!context.ImageExecution.IsRowFullyAttempted(write.RowIndex)) continue;
                if (!TableDescriptionWriter.TryFillEmptyCellsWithNA(table, write.RowIndex, write.ColumnIndex,
                    write.ColumnIndex, out error, beforeMutation: context.RecordWrite)) return false;
            }

            // 后置条件：占位文本必须与计划一致，否则视为坐标或结构已经漂移。
            for (var index = 0; index < plan.NaWrites.Count; index++)
            {
                var write = plan.NaWrites[index];
                if (!context.ImageExecution.IsRowFullyAttempted(write.RowIndex)) continue;
                string actual;
                try
                {
                    actual = TableCellInspector.CleanCellText(table.Cell(write.RowIndex, write.ColumnIndex).Range.Text);
                }
                catch (Exception ex)
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列 N/A 占位写入后无法复核：{2}", write.RowIndex, write.ColumnIndex, ex.Message);
                    return false;
                }

                if (!string.Equals(actual, write.Value, StringComparison.Ordinal))
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列 N/A 占位后置条件不满足：期望 [{2}]，实际 [{3}]。",
                        write.RowIndex,
                        write.ColumnIndex,
                        write.Value,
                        actual);
                    return false;
                }
            }

            context.BatchContext.ClearRowAvailability();
            return true;
        }

        // ------------------------------------------------------------ 后置条件

        public bool VerifyPostconditions(BatchInsertContext context, BatchInsertPreparedRun prepared, out string error)
        {
            error = null;
            var plan = prepared.Plan;

            int columns;
            try
            {
                columns = context.Table.Columns.Count;
            }
            catch (Exception ex)
            {
                error = "无法读取表格列数以完成后置条件校验：" + ex.Message;
                return false;
            }

            if (columns != plan.RequiredColumnCount)
            {
                error = string.Format(
                    "后置条件失败：期望 {0} 列，实际 {1} 列。", plan.RequiredColumnCount, columns);
                return false;
            }

            // 取消属于 PreserveCompleted：已写内容全部保留，因此不核对覆盖率。
            if (!_escapeMonitor.IsCancelled
                && context.SuccessCount + _plannedImageFailures != plan.Images.Count)
            {
                error = string.Format(
                    "后置条件失败：计划写入 {0} 张图片，实际成功 {1} 张、失败 {2} 张。",
                    plan.Images.Count,
                    context.SuccessCount,
                    _plannedImageFailures);
                return false;
            }

            return BatchInsertPlannedNumbering.VerifyPlannedNumbering(context, plan, out error)
                && context.NumberingBoundary != null && context.NumberingBoundary.TryVerify(out error);
        }

        private void Configure(BatchInsertContext context)
        {
            _statusBarUpdateInterval = context.StatusBarUpdateInterval;
            _memoryCleanInterval = context.MemoryCleanInterval;
            _activeDiagnostics = context.Diagnostics;
            _memoryManager.MemoryCleanInterval = context.MemoryCleanInterval;
            _memoryManager.FullGcInterval = context.FullGcInterval;
        }
    }
}
