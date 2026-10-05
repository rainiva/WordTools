using System;

namespace WordTools.Services.BatchInsert.Planning
{
    internal enum PlannedNumberingCellRole
    {
        Image, Title, Description, NaPlaceholder, UnusedOwnedCell
    }

    /// <summary>Final logical coordinates after row insertion and before title merging; no COM ownership.</summary>
    internal sealed class PlannedNumberingCleanup
    {
        public PlannedNumberingCleanup(int rowIndex, int columnIndex, PlannedNumberingCellRole role)
        {
            if (rowIndex < 1) throw new ArgumentOutOfRangeException(nameof(rowIndex));
            if (columnIndex < 1) throw new ArgumentOutOfRangeException(nameof(columnIndex));
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            Role = role;
        }

        public int RowIndex { get; }
        public int ColumnIndex { get; }
        public PlannedNumberingCellRole Role { get; }
    }
}
