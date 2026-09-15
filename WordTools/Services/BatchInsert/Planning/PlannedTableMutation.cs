namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>
    /// 结构性写操作。这些操作在旧实现中散落在执行循环里隐式发生，
    /// 现在必须在首次写入前一次性算清，才能保证失败时整体可恢复。
    /// </summary>
    internal sealed class PlannedTableMutation
    {
        public PlannedTableMutation(PlannedTableMutationKind kind, int rowIndex = 0, int count = 0)
        {
            Kind = kind;
            RowIndex = rowIndex;
            Count = count;
        }

        public PlannedTableMutationKind Kind { get; }

        /// <summary>相关起始行（1 基）；不涉及具体行时为 0。</summary>
        public int RowIndex { get; }

        /// <summary>数量（加列数、预分配行数）；不适用时为 0。</summary>
        public int Count { get; }
    }
}
