namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>一次图片放置。坐标是 1 基的行列号，来源为计划计算而非执行期搜索。</summary>
    internal sealed class PlannedImagePlacement
    {
        public PlannedImagePlacement(int rowIndex, int columnIndex, string filePath, int sequenceIndex)
        {
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            FilePath = filePath ?? string.Empty;
            SequenceIndex = sequenceIndex;
        }

        public int RowIndex { get; }

        public int ColumnIndex { get; }

        public string FilePath { get; }

        /// <summary>本次任务内的图片序号（0 基），用于描述与编号配对。</summary>
        public int SequenceIndex { get; }

        public override string ToString()
        {
            return string.Format("R{0}C{1} <- {2}", RowIndex, ColumnIndex, FilePath);
        }
    }
}
