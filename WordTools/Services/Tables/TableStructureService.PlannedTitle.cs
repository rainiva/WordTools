using Microsoft.Office.Interop.Word;
using System;

namespace WordTools.Services.Tables
{
    internal static partial class TableStructureService
    {
        /// <summary>The caller has already supplied and cleaned this planned row; no append or cursor search is allowed.</summary>
        internal static void PreparePlannedTitleRow(Table table, int rowIndex, Action beforeMutation = null)
        {
            var row = table.Rows[rowIndex];
            int count = row.Cells.Count;
            if (count > 1)
            {
                var first = row.Cells[1];
                var last = row.Cells[count];
                beforeMutation?.Invoke();
                first.Merge(last);
            }
        }
    }
}
