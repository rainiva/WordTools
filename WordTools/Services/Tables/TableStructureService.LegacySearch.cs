using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    internal static partial class TableStructureService
    {
        // Historical search/read APIs provision missing rows. Keep this side effect out of
        // TableCellInspector; new planned insertion uses read-only snapshots instead.
        internal static bool FindNextSuitableCell(Table tbl, int startRow,
            out int foundRow, out int foundCol, int preferredCol = 1)
        {
            foundRow = startRow;
            foundCol = preferredCol;
            if (tbl == null) return false;
            try
            {
                int maxRow = startRow + 10;
                for (int row = startRow; row <= maxRow; row++)
                {
                    EnsureRowExists(tbl, row);
                    if (tbl.Columns.Count < 1) continue;
                    bool col1Suitable = false;
                    try
                    {
                        col1Suitable = ImageRowPlanner.CanHostSingleImage(TableCellInspector.GetCellAvailability(tbl.Cell(row, 1), null));
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"[TableService] FindNextAvailableImageCell col1 check error: {ex.Message}");
                        col1Suitable = false;
                    }
                    if (!col1Suitable) continue;
                    bool col2Suitable = false;
                    if (tbl.Columns.Count >= 2)
                    {
                        try
                        {
                            col2Suitable = ImageRowPlanner.CanHostSingleImage(TableCellInspector.GetCellAvailability(tbl.Cell(row, 2), null));
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"[TableService] FindNextAvailableImageCell col2 check error: {ex.Message}");
                            col2Suitable = false;
                        }
                    }
                    if (preferredCol == 2)
                    {
                        if (col2Suitable) { foundRow = row; foundCol = 2; return true; }
                        if (col1Suitable) { foundRow = row; foundCol = 1; return true; }
                    }
                    else
                    {
                        if (col1Suitable) { foundRow = row; foundCol = 1; return true; }
                        if (col2Suitable) { foundRow = row; foundCol = 2; return true; }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] FindNextAvailableImageCell error: {ex.Message}");
            }
            return false;
        }

        internal static ImageCellAvailability GetProvisionedCellAvailability(
            Table tbl, int row, int col, ImageInsertionBatchContext context)
        {
            if (tbl == null || row < 1 || col < 1) return ImageCellAvailability.Blocked;
            if (context != null && context.TryGetCachedRowAvailability(row, out var cachedRow))
                return col == 1 ? cachedRow.LeftCell : cachedRow.RightCell;
            try
            {
                ImageRowAvailability rowAvailability = GetProvisionedImageRowAvailability(tbl, row, context);
                return col == 1 ? rowAvailability.LeftCell : rowAvailability.RightCell;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] GetCellAvailability error: {ex.Message}");
                return ImageCellAvailability.Blocked;
            }
        }

        internal static ImageRowAvailability GetProvisionedImageRowAvailability(
            Table tbl, int row, ImageInsertionBatchContext context)
        {
            if (context != null && context.TryGetCachedRowAvailability(row, out var cachedRow)) return cachedRow;
            ImageRowAvailability rowAvailability = new ImageRowAvailability(row,
                GetProvisionedCellAvailabilityCore(tbl, row, 1, context),
                GetProvisionedCellAvailabilityCore(tbl, row, 2, context));
            if (context != null) context.CacheRowAvailability(rowAvailability);
            return rowAvailability;
        }

        internal static ImageCellAvailability GetProvisionedCellAvailabilityForRow(
            Table tbl, int row, int col, int imagesPerRow, ImageInsertionBatchContext context)
        {
            if (imagesPerRow == 2) return GetProvisionedCellAvailability(tbl, row, col, context);
            if (tbl == null || row < 1 || col < 1) return ImageCellAvailability.Blocked;
            try { return GetProvisionedCellAvailabilityCore(tbl, row, col, context, imagesPerRow); }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] GetCellAvailabilityForRow error: {ex.Message}");
                return ImageCellAvailability.Blocked;
            }
        }

        internal static bool FindNextSuitableImageRow(Table tbl, int startRow, int imagesPerRow,
            out int foundRow, List<int> mergedCellRows, ImageInsertionBatchContext context)
        {
            if (imagesPerRow == 2) return FindNextSuitableImageRow(tbl, startRow, out foundRow, mergedCellRows, context);
            foundRow = startRow;
            if (tbl == null || startRow < 1 || imagesPerRow < 1) return false;
            int maxRow = GetImageRowSearchEndRow(startRow, tbl.Rows.Count);
            for (int row = startRow; row <= maxRow; row++)
            {
                EnsureRowExists(tbl, row, imagesPerRow);
                bool canHostAllColumns = true;
                for (int col = 1; col <= imagesPerRow; col++)
                {
                    var availability = GetProvisionedCellAvailabilityCore(tbl, row, col, context, imagesPerRow);
                    if (availability == ImageCellAvailability.Merged) AddMergedRow(mergedCellRows, row);
                    if (!ImageRowPlanner.CanHostSingleImage(availability)) { canHostAllColumns = false; break; }
                }
                if (canHostAllColumns) { foundRow = row; return true; }
            }
            return false;
        }

        internal static bool FindNextSuitableImageRow(Table tbl, int startRow, out int foundRow,
            List<int> mergedCellRows, ImageInsertionBatchContext context)
        {
            foundRow = startRow;
            if (tbl == null) return false;
            var currentRow = GetProvisionedImageRowAvailability(tbl, startRow, context);
            if (currentRow.HasMergedCell) AddMergedRow(mergedCellRows, currentRow.RowIndex);
            int maxRow = GetImageRowSearchEndRow(startRow, tbl.Rows.Count);
            int preferredRow = ImageRowPlanner.FindPreferredPairRow(currentRow,
                EnumerateFallbackRows(tbl, startRow + 1, maxRow, mergedCellRows, context), -1);
            if (preferredRow < 0) return false;
            foundRow = preferredRow;
            return true;
        }

        internal static int GetImageRowSearchEndRow(int startRow, int lastExistingRow)
            => lastExistingRow > startRow ? lastExistingRow : startRow;

        private static void AddMergedRow(List<int> mergedCellRows, int rowIndex)
        {
            if (mergedCellRows == null || rowIndex < 1) return;
            if (!mergedCellRows.Contains(rowIndex)) mergedCellRows.Add(rowIndex);
        }

        private static IEnumerable<ImageRowAvailability> EnumerateFallbackRows(Table tbl,
            int startRow, int endRow, List<int> mergedCellRows, ImageInsertionBatchContext context)
        {
            for (int row = startRow; row <= endRow; row++)
            {
                EnsureRowExists(tbl, row);
                var rowState = GetProvisionedImageRowAvailability(tbl, row, context);
                if (rowState.HasMergedCell) AddMergedRow(mergedCellRows, rowState.RowIndex);
                yield return rowState;
            }
        }

        private static ImageCellAvailability GetProvisionedCellAvailabilityCore(Table tbl, int row,
            int col, ImageInsertionBatchContext context, int imagesPerRow = 2)
        {
            EnsureRowExists(tbl, row, imagesPerRow);
            if (tbl.Columns.Count < col) return ImageCellAvailability.Blocked;
            int mergeTopRow;
            int mergeLeftCol;
            if (TableCellInspector.IsMergedCell(tbl, row, col, out mergeTopRow, out mergeLeftCol))
                return ImageCellAvailability.Merged;
            try { return TableCellInspector.GetCellAvailability(tbl.Cell(row, col), context); }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] GetCellAvailabilityCore error: {ex.Message}");
                return ImageCellAvailability.Merged;
            }
        }
    }
}
