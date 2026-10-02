using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Numbering;
using WordTools.Services.Images;
using WordTools.Services.Tables;

namespace WordTools.Services
{
    /// <summary>
    /// 接续插图执行器。
    ///
    /// 与普通模式执行器的根本区别：这里**只按 <see cref="BatchInsertPlan"/> 给出的坐标写入**，
    /// 不搜索「下一个可覆盖行」、不自行决定列数或插行位置。
    ///
    /// 执行顺序固定为：捕获行格式模板 → 捕获下游指纹 → 一次性插入全部新行 → 应用行格式模板
    /// → 清理计划内的纯 N/A 目标格 → 写入图片 → 写描述 → 写编号 → 复核下游指纹。
    /// 任一步失败即返回失败，由调用方的恢复会话整次回滚。
    /// </summary>
    internal sealed class BatchInsertContinuationExecutor : IBatchInsertContinuationWriter
    {
        private readonly IWordApplicationContext _appContext;
        private readonly IProgressReporter _progressReporter;
        private readonly EscapeKeyMonitor _escapeMonitor;
        private readonly BatchInsertStatusReporter _statusReporter;
        private readonly IWordImageCellWriter _imageWriter;

        internal BatchInsertContinuationExecutor(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            EscapeKeyMonitor escapeMonitor,
            IWordImageCellWriter imageWriter = null)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _progressReporter = progressReporter;
            _escapeMonitor = escapeMonitor ?? throw new ArgumentNullException(nameof(escapeMonitor));
            _imageWriter = imageWriter ?? WordImageCellWriter.Instance;
            _statusReporter = new BatchInsertStatusReporter(progressReporter);
        }

        bool IBatchInsertContinuationWriter.Execute(BatchInsertContext context, BatchInsertPlan plan, out string error)
            => Execute(context, plan, out error);

        internal bool Execute(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            if (context == null)
            {
                error = "执行上下文为空";
                return false;
            }

            if (plan == null)
            {
                error = "放置计划为空";
                return false;
            }

            var table = context.Table;
            var options = context.Request.Options;
            int targetRow = context.RowIndex;
            int targetColumn = context.Target != null ? context.Target.ColumnIndex : 1;

            // 1) 先捕获模板：必须在任何插入之前读，否则行号已经漂移。
            var imageRowTemplate = TableRowFormatService.Capture(table.Rows[targetRow]);
            if (!imageRowTemplate.Captured)
            {
                error = "无法读取接续图片行的格式，已停止以避免破坏原布局。";
                return false;
            }

            TableRowFormatSnapshot descriptionRowTemplate = null;
            if (options.NeedDescription)
            {
                // 计划在图片行下方新建默认描述行时（Task 2.2），
                // 目标行下面那一行是普通下游内容，绝不能当作模板或改写它；
                // 此时用图片行模板派生的默认描述格式（自动行高 + 水平居中）。
                bool insertsDefaultDescriptionRow = InsertsDefaultDescriptionRow(plan, targetRow);
                descriptionRowTemplate = insertsDefaultDescriptionRow
                    ? TableRowFormatSnapshot.CreateDefaultDescription(imageRowTemplate)
                    : TableRowFormatService.Capture(table.Rows[targetRow + 1]);
                if (!descriptionRowTemplate.Captured)
                {
                    error = "无法读取接续描述行的格式，已停止以避免破坏原布局。";
                    return false;
                }
            }

            // 2) 下游指纹：插入后必须逐行一致（内容、图片数、域数、顺序）。
            // 插入点只由计划给出：需要新建默认描述行时，描述行与后续新行属于同一批插入，
            // 插入点前移到图片行的下一行。
            int insertionPoint = plan.RowInsertions.Count > 0
                ? plan.RowInsertions[0].BeforeRowIndex
                : targetRow + (options.NeedDescription ? 2 : 1);
            var downstreamBefore = CaptureDownstream(table, insertionPoint);

            // 3) 一次性插入全部新行。
            int totalInsertedRows = 0;
            for (int i = 0; i < plan.RowInsertions.Count; i++)
            {
                totalInsertedRows += plan.RowInsertions[i].Count;
            }

            if (totalInsertedRows > 0)
            {
                // 接续复用「光标所在普通图片行」的列形作为可信模板：新增图片行/描述行都必须按它建立。
                InsertedRowShapeResult shapeResult;
                if (!TableStructureService.TryInsertRowsWithShape(
                    table, insertionPoint, totalInsertedRows, context.ColumnShape, out shapeResult))
                {
                    context.NewRowShape = BatchInsertNewRowShape.Rejected;
                    error = shapeResult.Message;
                    return false;
                }

                context.NewRowShape = shapeResult.Disposition == InsertedRowShapeDisposition.NormalizedOwnedRow
                    ? BatchInsertNewRowShape.NormalizedOwnedRow
                    : BatchInsertNewRowShape.InheritedMatch;

                // 计数只来自真实插行结果的 OwnedRowIndices，绝不从 NewRowShape 字符串反推。
                context.InsertedOwnedRowCount += shapeResult.OwnedRowIndices.Count;
                if (shapeResult.Disposition == InsertedRowShapeDisposition.NormalizedOwnedRow)
                {
                    context.NormalizedOwnedRowCount += shapeResult.OwnedRowIndices.Count;
                }

                // 4) 应用行格式模板：只复制允许的格式属性，不继承相邻行的内容或格式。
                if (!ApplyRowTemplates(
                    table, plan, insertionPoint, imageRowTemplate, descriptionRowTemplate, out error))
                {
                    return false;
                }
            }

            // 5) 清理计划内的纯 N/A 目标格（只有最终计划里的格子才会被清理）。
            if (!PreparePlannedCells(table, plan, options.ImagesPerRow, targetRow, out error))
            {
                return false;
            }

            // 6) 写入图片。
            for (int i = 0; i < plan.Images.Count; i++)
            {
                if (_escapeMonitor.ShouldCancel(_progressReporter))
                {
                    error = "用户取消了本次接续";
                    return false;
                }

                var placement = plan.Images[i];
                _statusReporter.Update(
                    i, plan.Images.Count, placement.FilePath, DateTime.Now, context.BatchContext.Diagnostics);
                _appContext.DoEvents();

                string insertError;
                bool inserted = _imageWriter.InsertImageFast(
                    table.Cell(placement.RowIndex, placement.ColumnIndex),
                    placement.FilePath,
                    out insertError,
                    options.MinHeight,
                    context.BatchContext);

                if (!inserted)
                {
                    // 接续模式下图片写入失败与异常具有相同的整体语义：整次恢复。
                    error = string.Format(
                        "第 {0} 行第 {1} 列插入图片失败：{2}",
                        placement.RowIndex,
                        placement.ColumnIndex,
                        insertError ?? "未知错误");
                    return false;
                }

                context.SuccessCount++;
                context.ProcessedCount++;
                context.BatchContext.ClearRowAvailability();
            }

            // 7) 描述与编号：只作用于计划内的列，前置列绝不触碰。
            if (!WriteDescriptions(table, plan, out error))
            {
                return false;
            }

            if (!WriteNumbering(table, plan, context, targetRow, targetColumn, out error))
            {
                return false;
            }

            context.RowIndex = insertionPoint + Math.Max(0, totalInsertedRows);
            context.BatchContext.ClearRowAvailability();

            // 8) 复核下游指纹：内容、顺序与格式必须与插入前一致，只是行号整体下移。
            var downstreamAfter = CaptureDownstream(table, insertionPoint + totalInsertedRows);
            if (!DownstreamMatches(downstreamBefore, downstreamAfter, out error))
            {
                return false;
            }

            return true;
        }

        /// <summary>
        /// 计划是否要在图片行下方新建一条默认描述行：此时批次的第一个动作就是
        /// DescriptionRow，且插入点正好是图片行的下一行。
        /// </summary>
        private static bool InsertsDefaultDescriptionRow(BatchInsertPlan plan, int targetRow)
        {
            return plan.RowInsertions.Count > 0
                && plan.RowInsertions[0].Kind == PlannedRowKind.DescriptionRow
                && plan.RowInsertions[0].BeforeRowIndex == targetRow + 1;
        }

        private static bool ApplyRowTemplates(
            Table table,
            BatchInsertPlan plan,
            int insertionPoint,
            TableRowFormatSnapshot imageTemplate,
            TableRowFormatSnapshot descriptionTemplate,
            out string error)
        {
            error = null;

            // 计划的行插入顺序与表格中新增行的物理顺序一致（图片行、描述行成对出现）。
            int row = insertionPoint;
            for (int i = 0; i < plan.RowInsertions.Count; i++)
            {
                var insertion = plan.RowInsertions[i];
                for (int n = 0; n < insertion.Count; n++, row++)
                {
                    var template = insertion.Kind == PlannedRowKind.ImageRow
                        ? imageTemplate
                        : descriptionTemplate;

                    string applyError;
                    if (!TableRowFormatService.TryApply(template, table.Rows[row], out applyError))
                    {
                        error = string.Format("应用第 {0} 行格式模板失败：{1}", row, applyError);
                        return false;
                    }
                }
            }

            return true;
        }

        /// <summary>
        /// 只清理最终计划确认的纯 N/A 目标格。其它类型一律不清理：出现漂移即失败并整次回滚。
        /// </summary>
        private static bool PreparePlannedCells(
            Table table, BatchInsertPlan plan, int imagesPerRow, int targetRow, out string error)
        {
            error = null;
            var inspectedRow = TableCellInspector.Inspect(table, targetRow, imagesPerRow);

            for (int i = 0; i < plan.Images.Count; i++)
            {
                var placement = plan.Images[i];
                if (placement.RowIndex != targetRow)
                {
                    // 新插入的行本来就是空的，无需清理。
                    continue;
                }

                var snapshot = inspectedRow.CellAt(placement.ColumnIndex);
                switch (snapshot.Kind)
                {
                    case TableCellContentKind.Empty:
                        break;
                    case TableCellContentKind.PureNaPlaceholder:
                        if (!TableCellReplacementService.PrepareCellForReplacement(
                            table.Cell(placement.RowIndex, placement.ColumnIndex),
                            snapshot,
                            allowNaPlaceholder: true,
                            allowLegacyOverwrite: false))
                        {
                            error = string.Format(
                                "第 {0} 行第 {1} 列的 N/A 占位格无法清理。", placement.RowIndex, placement.ColumnIndex);
                            return false;
                        }
                        break;
                    default:
                        // 计划之后状态发生漂移：拒绝而不是覆盖用户内容。
                        error = string.Format(
                            "第 {0} 行第 {1} 列在计划后发生了变化（当前为 {2}），已停止以避免覆盖内容。",
                            placement.RowIndex, placement.ColumnIndex, snapshot.Kind);
                        return false;
                }

                string numberingError;
                if (!TableNumberingService.TryRemoveNumberingFromImageCell(
                    table.Cell(placement.RowIndex, placement.ColumnIndex),
                    out numberingError))
                {
                    error = string.Format(
                        "第 {0} 行第 {1} 列无法清除图片格继承的编号：{2}",
                        placement.RowIndex,
                        placement.ColumnIndex,
                        numberingError ?? "未知错误");
                    return false;
                }
            }

            return true;
        }

        private static bool WriteDescriptions(Table table, BatchInsertPlan plan, out string error)
        {
            error = null;

            for (int i = 0; i < plan.Descriptions.Count; i++)
            {
                var write = plan.Descriptions[i];
                try
                {
                    var cell = table.Cell(write.RowIndex, write.ColumnIndex);
                    cell.Range.Text = write.Value;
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

            return true;
        }

        private static bool WriteNumbering(
            Table table,
            BatchInsertPlan plan,
            BatchInsertContext context,
            int targetRow,
            int targetColumn,
            out string error)
        {
            error = null;
            if (plan.Numberings.Count == 0)
            {
                return true;
            }

            Document document = null;
            try
            {
                document = table.Range.Document;
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "获取表格文档失败");
            }

            // 起始编号优先看同一图片行前置列对应的描述行，再向前扫描历史描述行。
            context.CurrentNumber = ResolveContinuationStartNumber(table, plan, targetRow, targetColumn);

            for (int i = 0; i < plan.Numberings.Count; i++)
            {
                var write = plan.Numberings[i];
                string numberingError;
                if (!BatchInsertExecutorHelpers.ApplyCellNumbering(
                    table, write.RowIndex, write.ColumnIndex, document,
                    context.Request.Options.UseNativeNumbering,
                    context.NumberAlignment,
                    context.CurrentNumber,
                    context.Request.Options.NumberPosition,
                    out numberingError))
                {
                    context.NumberingResult.RecordFailure(string.Format(
                        "第 {0} 行第 {1} 列：{2}",
                        write.RowIndex, write.ColumnIndex, numberingError ?? "插入编号失败"));
                    continue;
                }

                context.NumberingResult.RecordSuccess();
                context.CurrentNumber++;
            }

            return true;
        }

        /// <summary>
        /// 接续起始编号：先读同一图片行前置列对应描述格的最后有效编号，
        /// 读不到时回退到表格级扫描。绝不修改光标之前的编号，只读取。
        /// </summary>
        private static int ResolveContinuationStartNumber(
            Table table, BatchInsertPlan plan, int targetRow, int targetColumn)
        {
            if (targetColumn > 1)
            {
                for (int column = targetColumn - 1; column >= 1; column--)
                {
                    try
                    {
                        string text = TableCellInspector.CleanCellText(table.Cell(targetRow + 1, column).Range.Text);
                        int parsed;
                        if (NumberingTextParser.TryParseLeadingNumber(text, out parsed) && parsed > 0)
                        {
                            return parsed + 1;
                        }
                    }
                    catch (Exception ex)
                    {
                        BatchInsertExecutorHelpers.SafeIgnore(ex, "读取前置编号失败");
                    }
                }
            }

            try
            {
                return TableNumberingService.CalculateNextSequenceNumber(table, targetRow);
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "计算接续起始编号失败");
                return 1;
            }
        }

        // ------------------------------------------------------------ 下游指纹

        /// <summary>
        /// 下游语义指纹：逐行记录可见文本、图片数与域数。
        /// 只比较内容与相对顺序，不比较绝对行号（插行后行号必然整体后移）。
        /// </summary>
        private static List<string> CaptureDownstream(Table table, int fromRow)
        {
            var rows = new List<string>();
            int rowCount;
            try
            {
                rowCount = table.Rows.Count;
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "读取表格行数失败");
                return rows;
            }

            for (int row = Math.Max(1, fromRow); row <= rowCount; row++)
            {
                var builder = new StringBuilder();
                try
                {
                    int cellCount = table.Rows[row].Cells.Count;
                    for (int i = 1; i <= cellCount; i++)
                    {
                        Cell cell;
                        try
                        {
                            cell = table.Rows[row].Cells[i];
                        }
                        catch (Exception ex)
                        {
                            BatchInsertExecutorHelpers.SafeIgnore(ex, "读取下游单元格失败");
                            break;
                        }

                        builder.Append(TableCellInspector.CleanCellText(cell.Range.Text));
                        builder.Append('|');
                        builder.Append(cell.Range.InlineShapes.Count);
                        builder.Append('|');
                        builder.Append(cell.Range.Fields.Count);
                        builder.Append(';');
                    }
                }
                catch (Exception ex)
                {
                    BatchInsertExecutorHelpers.SafeIgnore(ex, "读取下游行失败");
                    // 读不到就显式标记，避免把不可读当成空内容而误判为“已保持”。
                    builder.Append("<unreadable>");
                }

                rows.Add(builder.ToString());
            }

            return rows;
        }

        private static bool DownstreamMatches(
            List<string> before, List<string> after, out string error)
        {
            error = null;
            if (before.Count != after.Count)
            {
                error = string.Format(
                    "下游内容行数发生变化：插入前 {0} 行，插入后 {1} 行。", before.Count, after.Count);
                return false;
            }

            for (int i = 0; i < before.Count; i++)
            {
                if (!string.Equals(before[i], after[i], StringComparison.Ordinal))
                {
                    error = string.Format(
                        "下游第 {0} 条内容在插入后发生变化：原 [{1}]，现 [{2}]。",
                        i + 1,
                        Trim(before[i]),
                        Trim(after[i]));
                    return false;
                }
            }

            return true;
        }

        private static string Trim(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            return value.Length <= 80 ? value : value.Substring(0, 80) + "…";
        }
    }
}
