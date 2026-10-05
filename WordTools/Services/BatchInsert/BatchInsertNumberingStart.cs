using System;
using Microsoft.Office.Interop.Word;
using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services.BatchInsert
{
    /// <summary>Reads original caption sources before structural writes; no execution-time fallback.</summary>
    internal static class BatchInsertNumberingStart
    {
        internal static int CalculateNextSequenceNumber(Table table, BatchInsertTarget target, BatchInsertRequest request,
            BatchInsertPreparedRun prepared, out string source)
        {
            source = "自动编号关闭";
            if (!request.Options.NeedAutoNumbering) return 1;
            bool reuse = request.IsContinuation && target.ColumnIndex > 1;
            foreach (var insertion in prepared.Plan.RowInsertions)
                if (insertion.Kind == PlannedRowKind.DescriptionRow
                    && insertion.BeforeRowIndex == target.RowIndex + 1) reuse = false;
            int next;
            string error;
            if (!TableNumberingService.TryCalculateNextSequenceNumber(table, target.RowIndex,
                prepared.Plan.RequiredColumnCount, out next, out source, out error,
                target.ColumnIndex - 1, reuse)) throw new InvalidOperationException(error);
            return next;
        }
    }
}
