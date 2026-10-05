using System;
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
            int requiredColumnCount)
        {
            RowInsertions = Copy(rowInsertions, EmptyInsertions);
            Images = Copy(images, EmptyImages);
            Descriptions = Copy(descriptions, EmptyWrites);
            Numberings = Copy(numberings, EmptyWrites);
            NaWrites = Copy(naWrites, EmptyWrites);
            TableMutations = Copy(tableMutations, EmptyMutations);
            RequiredColumnCount = requiredColumnCount;
            NumberingCleanupTargets = BuildNumberingCleanupTargets();
            MaxTargetRow = ComputeMaxTargetRow();
        }

        public IReadOnlyList<PlannedRowInsertion> RowInsertions { get; }

        public IReadOnlyList<PlannedImagePlacement> Images { get; }

        public IReadOnlyList<PlannedCellWrite> Descriptions { get; }

        public IReadOnlyList<PlannedCellWrite> Numberings { get; }

        public IReadOnlyList<PlannedCellWrite> NaWrites { get; }

        public IReadOnlyList<PlannedTableMutation> TableMutations { get; }

        public int RequiredColumnCount { get; }

        public IReadOnlyList<PlannedNumberingCleanup> NumberingCleanupTargets { get; }

        /// <summary>
        /// 计划用到的最大行号（1 基，0 表示计划不触碰任何行）。
        /// 行供给、恢复边界判定都以此为唯一依据，执行期不得再搜索行。
        /// </summary>
        public int MaxTargetRow { get; }

        /// <summary>
        /// 计划是否包含会改变表格结构的动作（行预分配、标题行）。
        /// 这类计划必须由操作级恢复会话统一覆盖，不能再嵌套编号撤销记录。
        /// 加列已不再是可能的结构动作：程序不修改既有表格的列数。
        /// </summary>
        public bool HasStructureMutation =>
            HasMutation(PlannedTableMutationKind.PreAllocateRows)
            || HasMutation(PlannedTableMutationKind.CreateTitleRow);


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
            || NumberingCleanupTargets.Count > 0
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

        private int ComputeMaxTargetRow()
        {
            var max = 0;
            for (var index = 0; index < NumberingCleanupTargets.Count; index++)
            {
                max = Math.Max(max, NumberingCleanupTargets[index].RowIndex);
            }
            for (var index = 0; index < Images.Count; index++)
            {
                max = Math.Max(max, Images[index].RowIndex);
            }

            for (var index = 0; index < Descriptions.Count; index++)
            {
                max = Math.Max(max, Descriptions[index].RowIndex);
            }

            for (var index = 0; index < Numberings.Count; index++)
            {
                max = Math.Max(max, Numberings[index].RowIndex);
            }

            for (var index = 0; index < NaWrites.Count; index++)
            {
                max = Math.Max(max, NaWrites[index].RowIndex);
            }

            for (var index = 0; index < RowInsertions.Count; index++)
            {
                max = Math.Max(max, RowInsertions[index].BeforeRowIndex);
            }

            for (var index = 0; index < TableMutations.Count; index++)
            {
                max = Math.Max(max, TableMutations[index].RowIndex);
            }

            return max;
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

            return Array.AsReadOnly(copy);
        }

        private IReadOnlyList<PlannedNumberingCleanup> BuildNumberingCleanupTargets()
        {
            var targets = new List<PlannedNumberingCleanup>();
            var roles = new Dictionary<Tuple<int, int>, PlannedNumberingCellRole>();
            Action<int, int, PlannedNumberingCellRole> add = (row, column, role) =>
            {
                var key = Tuple.Create(row, column);
                PlannedNumberingCellRole existing;
                if (roles.TryGetValue(key, out existing))
                {
                    if (existing != role)
                        throw new ArgumentException("Conflicting numbering cleanup roles for the same cell.");
                    return;
                }
                targets.Add(new PlannedNumberingCleanup(row, column, role));
                roles.Add(key, role);
            };
            foreach (var image in Images) add(image.RowIndex, image.ColumnIndex, PlannedNumberingCellRole.Image);
            // Description and numbering writes share one cell role, even when automatic numbering is disabled.
            foreach (var write in Descriptions) add(write.RowIndex, write.ColumnIndex, PlannedNumberingCellRole.Description);
            foreach (var write in Numberings) add(write.RowIndex, write.ColumnIndex, PlannedNumberingCellRole.Description);
            foreach (var write in NaWrites) add(write.RowIndex, write.ColumnIndex, PlannedNumberingCellRole.NaPlaceholder);
            foreach (var mutation in TableMutations)
            {
                if (mutation.Kind != PlannedTableMutationKind.CreateTitleRow) continue;
                for (var column = 1; column <= RequiredColumnCount; column++)
                    add(mutation.RowIndex, column, PlannedNumberingCellRole.Title);
            }
            // Runtime row ownership must not be inferred from table extent or added to this immutable plan.
            return targets.AsReadOnly();
        }
    }
}
