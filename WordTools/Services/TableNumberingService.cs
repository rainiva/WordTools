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
            Action<string> progressCallback = null,
            int? scanStartRow = null)
        {
            // 唯一计划路径：Reader → Planner → Executor。
            // 旧三分支刷新实现（regex 快路径 / InlineShapes 慢路径）已删除。
            return new NumberingRefreshUseCase().Execute(new NumberingRefreshCommand
            {
                Table = tbl,
                Document = doc,
                ScanStartRow = scanStartRow,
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

        /// <summary>从前面的最后一个编号接续；列数省略或为 0 时读取表格实际列数。</summary>
        public static int CalculateNextSequenceNumber(Table tbl, int startRow, int tableColCount = 0)
        {
            return NumberingScanService.CalculateNextSequenceNumber(tbl, startRow, tableColCount);
        }

        internal static bool TryCalculateNextSequenceNumber(Table table, int startRow, int columns,
            out int next, out string source, out string error, int precedingColumns = 0, bool readSameRow = false)
            => NumberingScanService.TryCalculateNextSequenceNumber(table, startRow, columns,
                out next, out source, out error, precedingColumns, readSameRow);

        internal static bool TryRemoveNumberingFromImageCell(Cell cell, out string error, Action beforeMutation = null)
        {
            return TryRemoveListNumberingFromCell(cell, out error, beforeMutation);
        }

        internal static bool TryRemoveListNumberingFromCell(Cell cell, out string error, Action beforeMutation = null)
            => NumberingClearService.TryRemoveListNumberingFromCell(cell, out error, beforeMutation);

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
