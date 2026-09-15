using System.Collections.Generic;

namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>
    /// 一次任务的完整放置计划。所有集合在构造时复制并只读暴露，
    /// 执行器只按计划写入，不再自行搜索下一可覆盖行或决定列数。
    /// </summary>
    internal sealed class BatchInsertPlan
    {
        private static readonly PlannedRowInsertion[] EmptyInsertions = new PlannedRowInsertion[0];
        private static readonly PlannedImagePlacement[] EmptyImages = new PlannedImagePlacement[0];
        private static readonly PlannedCellWrite[] EmptyWrites = new PlannedCellWrite[0];
        private static readonly PlannedTableMutation[] EmptyMutations = new PlannedTableMutation[0];

        public BatchInsertPlan(
            IReadOnlyList<PlannedRowInsertion> rowInsertions,
            IReadOnlyList<PlannedImagePlacement> images,
            IReadOnlyList<PlannedCellWrite> descriptions,
            IReadOnlyList<PlannedCellWrite> numberings,
            IReadOnlyList<PlannedCellWrite> naWrites,
            IReadOnlyList<PlannedTableMutation> tableMutations,
            int requiredColumnCount,
            bool requiresColumnExpansion)
        {
            RowInsertions = Copy(rowInsertions, EmptyInsertions);
            Images = Copy(images, EmptyImages);
            Descriptions = Copy(descriptions, EmptyWrites);
            Numberings = Copy(numberings, EmptyWrites);
            NaWrites = Copy(naWrites, EmptyWrites);
            TableMutations = Copy(tableMutations, EmptyMutations);
            RequiredColumnCount = requiredColumnCount;
            RequiresColumnExpansion = requiresColumnExpansion;
        }

        public IReadOnlyList<PlannedRowInsertion> RowInsertions { get; }

        public IReadOnlyList<PlannedImagePlacement> Images { get; }

        public IReadOnlyList<PlannedCellWrite> Descriptions { get; }

        public IReadOnlyList<PlannedCellWrite> Numberings { get; }

        public IReadOnlyList<PlannedCellWrite> NaWrites { get; }

        public IReadOnlyList<PlannedTableMutation> TableMutations { get; }

        public int RequiredColumnCount { get; }

        public bool RequiresColumnExpansion { get; }

        /// <summary>插入的图片行数量（不含描述行）。</summary>
        public int InsertedImageRowCount => CountRows(PlannedRowKind.ImageRow);

        /// <summary>插入的描述行数量。</summary>
        public int InsertedDescriptionRowCount => CountRows(PlannedRowKind.DescriptionRow);

        public bool HasCellWrites =>
            Descriptions.Count > 0 || Numberings.Count > 0 || NaWrites.Count > 0;

        /// <summary>计划是否包含任何文档写入。</summary>
        public bool HasAnyWrite =>
            Images.Count > 0
            || HasCellWrites
            || RowInsertions.Count > 0
            || TableMutations.Count > 0;

        public bool HasMutation(PlannedTableMutationKind kind)
        {
            for (int i = 0; i < TableMutations.Count; i++)
            {
                if (TableMutations[i].Kind == kind)
                {
                    return true;
                }
            }

            return false;
        }

        private int CountRows(PlannedRowKind kind)
        {
            int total = 0;
            for (int i = 0; i < RowInsertions.Count; i++)
            {
                if (RowInsertions[i].Kind == kind)
                {
                    total += RowInsertions[i].Count;
                }
            }

            return total;
        }

        private static IReadOnlyList<T> Copy<T>(IReadOnlyList<T> source, T[] empty)
        {
            if (source == null || source.Count == 0)
            {
                return empty;
            }

            var copy = new T[source.Count];
            for (int i = 0; i < source.Count; i++)
            {
                copy[i] = source[i];
            }

            return copy;
        }
    }
}
