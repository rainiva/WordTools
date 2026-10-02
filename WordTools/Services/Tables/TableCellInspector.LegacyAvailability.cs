using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Tables
{
    internal static partial class TableCellInspector
    {
        internal static bool IsCellSuitableForImage(Cell targetCell)
            => ImageRowPlanner.CanHostSingleImage(GetCellAvailability(targetCell, null));

        // Legacy availability reports overwrite eligibility without clearing candidate cells.
        internal static ImageCellAvailability GetCellAvailability(Cell targetCell, ImageInsertionBatchContext context)
        {
            if (targetCell == null) return ImageCellAvailability.Blocked;
            Stopwatch availabilityWatch = Stopwatch.StartNew();
            try
            {
                try
                {
                    int rowIdx = targetCell.RowIndex;
                    int colIdx = targetCell.ColumnIndex;
                    if (rowIdx < 1 || colIdx < 1) return ImageCellAvailability.Blocked;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[TableService] GetImageCellAvailability index access error: {ex.Message}");
                    return ImageCellAvailability.Blocked;
                }
                if (targetCell.Range.InlineShapes.Count > 0) return ImageCellAvailability.OverwriteImage;
                if (HasFloatingShapeInCell(targetCell, context)) return ImageCellAvailability.OverwriteImage;
                if (TableCellReplacementService.HasNumbering(targetCell)) return ImageCellAvailability.OverwriteText;
                string cellText = CleanCellText(targetCell.Range.Text);
                if (string.IsNullOrEmpty(cellText)) return ImageCellAvailability.Available;
                return ImageCellAvailability.OverwriteText;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] GetImageCellAvailability error: {ex.Message}");
                return ImageCellAvailability.Blocked;
            }
            finally
            {
                availabilityWatch.Stop();
                if (context != null)
                    context.Diagnostics.RecordCellAvailabilityCheck(availabilityWatch.ElapsedMilliseconds);
            }
        }

        private static bool HasFloatingShapeInCell(Cell targetCell, ImageInsertionBatchContext context)
        {
            Stopwatch lookupWatch = Stopwatch.StartNew();
            try
            {
                Range cellRange = targetCell.Range;
                FloatingShapeIndex index = context != null
                    ? context.GetOrCreateFloatingShapeIndex(() => BuildFloatingShapeIndex(cellRange.Document.Shapes))
                    : BuildFloatingShapeIndex(cellRange.Document.Shapes);
                return index.HasShapeInRange(cellRange.Start, cellRange.End);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] HasFloatingShapeInCell error: {ex.Message}");
            }
            finally
            {
                lookupWatch.Stop();
                if (context != null) context.Diagnostics.RecordFloatingShapeLookup(lookupWatch.ElapsedMilliseconds);
            }
            return false;
        }

        private static FloatingShapeIndex BuildFloatingShapeIndex(Shapes shapes)
        {
            var anchors = new List<FloatingShapeAnchor>();
            if (shapes == null) return FloatingShapeIndex.Create(anchors);
            for (int i = 1; i <= shapes.Count; i++)
            {
                try
                {
                    var shape = shapes[i];
                    if (shape != null && shape.Anchor != null)
                        anchors.Add(new FloatingShapeAnchor(shape.Anchor.Start, shape.Anchor.End));
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[TableService] BuildFloatingShapeIndex iteration error: {ex.Message}");
                }
            }
            return FloatingShapeIndex.Create(anchors);
        }

        internal static bool IsMergedCell(Table tbl, int row, int col, out int mergeTopRow, out int mergeLeftCol)
        {
            mergeTopRow = row;
            mergeLeftCol = col;
            if (tbl == null || row < 1 || col < 1) return false;
            try
            {
                Cell cell = tbl.Cell(row, col);
                int actualRow = cell.RowIndex;
                int actualCol = cell.ColumnIndex;
                if (actualRow != row || actualCol != col)
                {
                    mergeTopRow = actualRow;
                    mergeLeftCol = actualCol;
                    return true;
                }
                if (tbl.Rows.Count >= row && tbl.Columns.Count > 1)
                {
                    if (ShouldTreatCellCountMismatchAsMerged(col, tbl.Rows[row].Cells.Count, tbl.Columns.Count))
                    {
                        mergeTopRow = row;
                        mergeLeftCol = col;
                        return true;
                    }
                }
                return false;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] IsMergedCell error: {ex.Message}");
                mergeTopRow = row;
                mergeLeftCol = col;
                return true;
            }
        }

        internal static int GetMergedRowSpan(Table tbl, int topRow, int leftCol)
        {
            try
            {
                int span = 1;
                while (topRow + span <= tbl.Rows.Count)
                {
                    Cell nextCell = tbl.Cell(topRow + span, leftCol);
                    if (nextCell.RowIndex == topRow && nextCell.ColumnIndex == leftCol) span++;
                    else break;
                }
                return span;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] GetMergedRowSpan error: {ex.Message}");
                return 1;
            }
        }
    }
}
