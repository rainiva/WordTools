using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;
using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services.Tables
{
    internal static class TableDescriptionWriter
    {
        /// <summary>
        /// 普通与续插共用的计划描述写入。仅成功图片的对应格可写；保护检查失败立即返回，
        /// 由模式的既有恢复边界处理，不在此建立另一个 Undo 会话。
        /// </summary>
        internal static bool TryWritePlannedDescriptions(Table table, BatchInsertPlan plan,
            BatchInsertImageExecution images, Action beforeMutation, out string error)
        {
            error = null;
            foreach (var write in plan.Descriptions)
            {
                if (!images.ShouldWriteDescription(write.RowIndex, write.ColumnIndex)) continue;
                try
                {
                    var cell = table.Cell(write.RowIndex, write.ColumnIndex);
                    string originalText;
                    if (!BatchInsertNumberingBoundary.TryValidateTargetCell(cell,
                        PlannedNumberingCellRole.Description, out originalText, out error)) return false;
                    var range = cell.Range;
                    beforeMutation?.Invoke();
                    range.Text = write.Value;
                    var format = cell.Range.ParagraphFormat;
                    beforeMutation?.Invoke();
                    format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                    beforeMutation?.Invoke();
                    cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                }
                catch (Exception ex)
                {
                    error = string.Format("写入第 {0} 行第 {1} 列描述失败：{2}",
                        write.RowIndex, write.ColumnIndex, ex.Message);
                    return false;
                }
            }
            return true;
        }

        internal static void CreateTitleRow(Table tbl, ref int rowIndex, string titleText, int imagesPerRow = 2)
        {
            if (tbl == null) return;
            try
            {
                TableStructureService.PrepareTitleRow(tbl, ref rowIndex, Math.Max(1, imagesPerRow));
                tbl.Cell(rowIndex, 1).Range.Text = titleText;
                tbl.Rows[rowIndex].Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                rowIndex++;
            }
            catch (Exception ex) { WordToolsLog.Warn("[TableService] CreateTitleRow error: " + ex.Message); }
        }

        internal static bool TryCreateTitleRow(Table tbl, ref int rowIndex, string titleText, int imagesPerRow, out string error, Action beforeMutation = null)
        {
            error = null;
            if (tbl == null) { error = "表格为空"; return false; }
            if (imagesPerRow < 1) imagesPerRow = 1;
            try
            {
                // Planned execution has already supplied and cleaned the row. The legacy helper appends
                // rows and probes logical columns, neither of which is valid after a title was merged.
                foreach (Cell cell in tbl.Rows[rowIndex].Cells)
                {
                    string text;
                    if (!BatchInsertNumberingBoundary.TryValidateTargetCell(cell, PlannedNumberingCellRole.Title, out text, out error)) return false;
                }
                TableStructureService.PreparePlannedTitleRow(tbl, rowIndex, beforeMutation);
                var row = tbl.Rows[rowIndex];
                var titleRange = row.Cells[1].Range;
                beforeMutation?.Invoke();
                titleRange.Text = titleText;
                var paragraphFormat = row.Range.ParagraphFormat;
                beforeMutation?.Invoke();
                paragraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                rowIndex++;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        // Retain legacy best-effort writes and cursor advancement only after all writes succeed.
        internal static void InsertFileNameDescriptionRow(Table tbl, ref int rowIndex,
            string[] descriptions, bool isFilePath = true, bool removeNumberPrefix = false, int imagesPerRow = 2)
        {
            if (tbl == null) return;
            if (imagesPerRow < 1) imagesPerRow = 1;
            try
            {
                TableStructureService.EnsureRowExists(tbl, rowIndex, imagesPerRow);
                for (int i = 0; i < Math.Min(descriptions.Length, imagesPerRow); i++)
                {
                    string displayText;
                    if (isFilePath)
                    {
                        displayText = FileService.GetFileNameWithoutExtension(descriptions[i]);
                        if (removeNumberPrefix)
                            displayText = FileService.StripLeadingNumberPrefix(displayText);
                    }
                    else displayText = descriptions[i];
                    var cell = tbl.Cell(rowIndex, i + 1);
                    cell.Range.Text = displayText;
                    cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                    cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                }
                for (int col = descriptions.Length + 1; col <= imagesPerRow; col++)
                {
                    var emptyCell = tbl.Cell(rowIndex, col);
                    emptyCell.Range.Text = "";
                    emptyCell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                    emptyCell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                }
                rowIndex++;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[TableService] InsertFileNameDescriptionRow error: {ex.Message}");
            }
        }

        internal static void FillEmptyCellsWithNA(Table tbl, int rowIndex, int startCol, int endCol)
        {
            string error;
            if (!TryFillEmptyCellsWithNA(tbl, rowIndex, startCol, endCol, out error, strictPlannedTarget: false))
                WordToolsLog.Warn("[TableService] FillEmptyCellsWithNA error: " + error);
        }

        internal static bool TryFillEmptyCellsWithNA(Table tbl, int rowIndex, int startCol, int endCol, out string error, bool strictPlannedTarget = true, Action beforeMutation = null)
        {
            error = null;
            if (tbl == null) { error = "表格为空"; return false; }
            try
            {
                if (rowIndex < 1 || rowIndex > tbl.Rows.Count || startCol < 1 || endCol > tbl.Columns.Count)
                { error = "N/A目标坐标无效"; return false; }
                for (int col = startCol; col <= endCol; col++)
                {
                    var cell = tbl.Cell(rowIndex, col);
                    string text;
                    if (strictPlannedTarget && !BatchInsertNumberingBoundary.TryValidateTargetCell(cell, PlannedNumberingCellRole.NaPlaceholder, out text, out error)) return false;
                    var range = cell.Range;
                    beforeMutation?.Invoke();
                    range.Text = "N/A";
                    var paragraphFormat = cell.Range.ParagraphFormat;
                    beforeMutation?.Invoke();
                    paragraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                    beforeMutation?.Invoke();
                    cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                }
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }
}
