using System;

namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>
    /// 一次行插入。所有插入都发生在 <see cref="BeforeRowIndex"/> 之前，
    /// 且同一次任务的插入共享同一插入点，保证下游内容整体下移而不被打散。
    /// </summary>
    internal sealed class PlannedRowInsertion
    {
        public PlannedRowInsertion(int beforeRowIndex, PlannedRowKind kind, int count = 1)
        {
            if (count < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(count));
            }

            BeforeRowIndex = beforeRowIndex;
            Kind = kind;
            Count = count;
        }

        public int BeforeRowIndex { get; }

        public PlannedRowKind Kind { get; }

        public int Count { get; }
    }
}
