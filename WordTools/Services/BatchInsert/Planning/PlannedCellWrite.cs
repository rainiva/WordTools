namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>一次单元格写入（描述、编号或 N/A 占位）。</summary>
    internal sealed class PlannedCellWrite
    {
        public PlannedCellWrite(int rowIndex, int columnIndex, string value, PlannedCellWriteKind kind)
        {
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            Value = value ?? string.Empty;
            Kind = kind;
        }

        public int RowIndex { get; }

        public int ColumnIndex { get; }

        public string Value { get; }

        public PlannedCellWriteKind Kind { get; }
    }
}
