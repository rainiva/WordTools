using Microsoft.Office.Interop.Word;
using System;
using System.Diagnostics;

namespace WordTools.Services.Tables
{
    internal static class TableSelectionReader
    {
        internal static bool IsTableFixedColumnWidth(Table tbl)
        {
            if (tbl == null) return false;
            try { return !tbl.AllowAutoFit; }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[TableService] IsTableFixedColumnWidth error: {ex.Message}");
                return false;
            }
        }

        internal static bool IsSelectionInTable(Selection selection)
        {
            if (selection == null) return false;
            return (bool)selection.Information[WdInformation.wdWithInTable];
        }

        internal static bool IsSelectionInFirstColumn(Selection selection)
        {
            if (!IsSelectionInTable(selection)) return false;
            return selection.Cells[1].ColumnIndex == 1;
        }

        internal static Table GetCurrentTable(Selection selection)
        {
            if (!IsSelectionInTable(selection)) return null;
            return selection.Tables[1];
        }
    }
}
