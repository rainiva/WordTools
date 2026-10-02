using System;
using Microsoft.Office.Interop.Word;
using Range = Microsoft.Office.Interop.Word.Range;
using WordTools.Services.Numbering;

namespace WordTools.Services
{
    /// <summary>
    /// 表格编号公共门面，保持既有入口并委托给职责化编号服务。
    /// </summary>
    public static class TableNumberingService
    {
        public static void RefreshTableNumbering(
            Table tbl,
            Document doc,
            int alignment = 2,
            Action<string> progressCallback = null)
        {
            RefreshTableNumberingWithResult(tbl, doc, alignment, progressCallback);
        }

        internal static NumberingOperationResult RefreshTableNumberingWithResult(
            Table tbl,
            Document doc,
            int alignment = 2,
            Action<string> progressCallback = null)
        {
            // V2 Task 7：唯一计划路径（Reader → Planner → Executor）。
            // 旧三分支刷新实现（regex 快路径 / InlineShapes 慢路径）已删除。
            return new NumberingRefreshUseCase().Execute(new NumberingRefreshCommand
            {
                Table = tbl,
                Document = doc,
                Alignment = alignment,
                Progress = progressCallback,
            });
        }

        public static int ClearTableNumbering(
            Table tbl,
            int startRow = 1,
            Action<string> progressCallback = null)
        {
            return NumberingClearService.ClearTableNumbering(
                tbl,
                startRow,
                progressCallback,
                NumberingScanService.ExtractNumberFromCellText);
        }

        public static void AddNumberingToDescriptionRows(
            Table tbl,
            Document doc,
            int startRow = 1,
            int alignment = 1,
            bool needAutoNumbering = false,
            Action<string> progressCallback = null)
        {
            NumberingScanService.AddNumberingToDescriptionRows(
                tbl,
                doc,
                startRow,
                alignment,
                needAutoNumbering,
                progressCallback);
        }

        public static int CalculateNextSequenceNumber(Table tbl, int startRow, int tableColCount = 2)
        {
            return NumberingScanService.CalculateNextSequenceNumber(tbl, startRow, tableColCount);
        }

        internal static bool TryRemoveNumberingFromImageCell(Cell cell, out string error)
        {
            error = null;
            if (cell == null)
            {
                error = "图片目标单元格为空";
                return false;
            }

            try
            {
                Range range = cell.Range.Duplicate;
                range.SetRange(range.Start, range.End - 1);
                range.ListFormat.RemoveNumbers();
                if (range.ListFormat.ListType == WdListType.wdListNoNumbering)
                {
                    return true;
                }

                error = "清除后目标单元格仍带有 Word 列表编号";
                return false;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        public static bool InsertNativeNumber(
            Table tbl,
            int row,
            int col,
            Document doc,
            WdParagraphAlignment alignment,
            int number)
        {
            return NumberingWriteService.TryInsertNativeNumber(
                tbl,
                row,
                col,
                doc,
                alignment,
                number,
                out _);
        }

        public static bool InsertNumberText(
            Table tbl,
            int row,
            int col,
            WdParagraphAlignment alignment,
            int number,
            bool skipFieldCheck = false,
            int numberPosition = 1)
        {
            return NumberingWriteService.TryInsertNumberText(
                tbl,
                row,
                col,
                alignment,
                number,
                skipFieldCheck,
                numberPosition,
                out _);
        }

        public static void InsertSeqField(
            Table tbl,
            int rowIdx,
            int colIdx,
            WdParagraphAlignment alignment,
            ref bool isFirstSeqField,
            int startNumber)
        {
            NumberingWriteService.InsertSeqField(
                tbl,
                rowIdx,
                colIdx,
                alignment,
                ref isFirstSeqField,
                startNumber);
        }
    }
}
