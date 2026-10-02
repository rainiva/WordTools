using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    internal static class TableDescriptionWriter
    {
        internal static void CreateTitleRow(Table tbl, ref int rowIndex, string titleText, int imagesPerRow = 2)
        {
            if (tbl == null) return;
            if (imagesPerRow < 1) imagesPerRow = 1;
            try
            {
                TableStructureService.PrepareTitleRow(tbl, ref rowIndex, imagesPerRow);
                tbl.Cell(rowIndex, 1).Range.Text = titleText;
                tbl.Rows[rowIndex].Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                rowIndex++;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] CreateTitleRow error: {ex.Message}");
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
                Debug.WriteLine($"[TableService] InsertFileNameDescriptionRow error: {ex.Message}");
            }
        }

        internal static void FillEmptyCellsWithNA(Table tbl, int rowIndex, int startCol, int endCol)
        {
            if (tbl == null) return;
            try
            {
                if (rowIndex < 1 || rowIndex > tbl.Rows.Count) return;
                if (startCol < 1 || endCol > tbl.Columns.Count) return;
                for (int col = startCol; col <= endCol; col++)
                {
                    var cell = tbl.Cell(rowIndex, col);
                    cell.Range.Text = "N/A";
                    cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                    cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] FillEmptyCellsWithNA error: {ex.Message}");
            }
        }
    }
}
