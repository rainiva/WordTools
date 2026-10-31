using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    internal static partial class TableStructureService
    {
        // Compatibility APIs retain the old best-effort failure boundary. Planned insertion
        // uses TryInsertRowsWithShape and validates its postconditions before continuing.
        // imagesPerRow is retained for compatibility; this API never changes columns.
        internal static void EnsureRowExists(Table tbl, int rowIndex, int imagesPerRow)
        {
            if (tbl == null) return;
            try
            {
                int currentRowCount = tbl.Rows.Count;
                int rowsToAdd = rowIndex - currentRowCount;
                if (rowsToAdd > 0)
                {
                    for (int i = 0; i < rowsToAdd; i++) tbl.Rows.Add();
                }
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[TableService] EnsureRowExists error: {ex.Message}");
            }
        }

        // The caller owns the text write and the outer error boundary. Preserve the legacy
        // cursor change before a failed row append, and never merge a cell with itself.
        internal static void PrepareTitleRow(Table tbl, ref int rowIndex, int imagesPerRow)
        {
            EnsureRowExists(tbl, rowIndex, imagesPerRow);
            bool currentRowIsEmpty = false;
            try
            {
                bool hasImage = false;
                bool hasText = false;
                int inspectColumns = Math.Min(imagesPerRow, tbl.Columns.Count);
                for (int col = 1; col <= inspectColumns; col++)
                {
                    var cell = tbl.Cell(rowIndex, col);
                    if (cell.Range.InlineShapes.Count > 0)
                    {
                        hasImage = true;
                        break;
                    }
                    if (!string.IsNullOrEmpty(TableCellInspector.CleanCellText(cell.Range.Text)))
                    {
                        hasText = true;
                        break;
                    }
                }
                currentRowIsEmpty = !hasImage && !hasText;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[TableService] CreateTitleRow empty check error: {ex.Message}");
            }
            if (!currentRowIsEmpty)
            {
                rowIndex++;
                tbl.Rows.Add();
            }
            tbl.Rows.Add();
            if (imagesPerRow > 1)
                tbl.Cell(rowIndex, 1).Merge(tbl.Cell(rowIndex, imagesPerRow));
        }
    }
}
