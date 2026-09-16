using System;
using System.Collections.Generic;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 一次批量插图在「首次写入之前」就已经确定的全部只读结果。
    ///
    /// 设计约束（发布阻断修复计划 Task 1.1）：
    /// - 不可变：计划、分组、无效文件、原始列数与列动作在准备阶段一次性确定；
    /// - 只读来源：由 <see cref="BatchInsertPlanPreparationService"/> 产生，过程中不写 Word；
    /// - 执行器只消费它，不再自行校验文件或重新推导布局。
    /// </summary>
    internal sealed class BatchInsertPreparedRun
    {
        internal BatchInsertPreparedRun(
            BatchInsertPlan plan,
            IReadOnlyList<BatchInsertPlanningGroup> groups,
            IReadOnlyList<(string fileName, string errorReason)> invalidFiles,
            TableColumnShapeSnapshot columnShape,
            BatchInsertColumnAction columnAction)
        {
            Plan = plan ?? throw new ArgumentNullException(nameof(plan));
            Groups = groups ?? throw new ArgumentNullException(nameof(groups));
            InvalidFiles = invalidFiles ?? throw new ArgumentNullException(nameof(invalidFiles));
            ColumnShape = columnShape ?? TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonRowNotCaptured);
            ColumnAction = columnAction;
        }

        internal BatchInsertPlan Plan { get; }

        internal IReadOnlyList<BatchInsertPlanningGroup> Groups { get; }

        internal IReadOnlyList<(string fileName, string errorReason)> InvalidFiles { get; }

        /// <summary>
        /// 写前捕获的可信普通行列形（三态）。执行器与新行恢复都以它为准，
        /// 不再重新读取 <c>Table.Columns.Count</c>。
        /// </summary>
        internal TableColumnShapeSnapshot ColumnShape { get; }

        /// <summary>准备阶段读到的真实列数（诊断字段，不是列形判定依据）。</summary>
        internal int OriginalColumnCount => ColumnShape.ActualColumnCount ?? 0;

        internal BatchInsertColumnAction ColumnAction { get; }

        /// <summary>本次计划中通过预检的有效图片总数。</summary>
        internal int ValidFileCount
        {
            get
            {
                var total = 0;
                for (var index = 0; index < Groups.Count; index++)
                {
                    total += Groups[index]?.Files?.Count ?? 0;
                }

                return total;
            }
        }
    }

    /// <summary>
    /// 准备阶段读到的只读表格视图。
    /// </summary>
    internal sealed class BatchInsertPreparationSnapshot
    {
        internal BatchInsertPreparationSnapshot(
            IReadOnlyList<TableRowSnapshot> rows,
            TableColumnShapeSnapshot columnShape,
            bool tableUsesFixedColumnWidth)
        {
            Rows = rows ?? throw new ArgumentNullException(nameof(rows));
            ColumnShape = columnShape ?? TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonRowNotCaptured);
            TableUsesFixedColumnWidth = tableUsesFixedColumnWidth;
        }

        /// <summary>按行号索引：第 i 个元素对应第 i+1 行；未读取的行用 null 占位。</summary>
        internal IReadOnlyList<TableRowSnapshot> Rows { get; }

        /// <summary>目标图片行的列形判定结果（三态）。</summary>
        internal TableColumnShapeSnapshot ColumnShape { get; }

        /// <summary>
        /// 整表列数，仅供诊断与审计；**不得**用作列形判定依据
        /// （混合宽度或含合并行的表格里它不可靠）。
        /// </summary>
        internal int TableColumnCount => ColumnShape.ActualColumnCount ?? 0;

        internal bool TableUsesFixedColumnWidth { get; }
    }

    /// <summary>
    /// 准备阶段的只读数据来源。接口里**没有任何写方法**，
    /// 因此「准备过程只读」由类型本身保证，而不是靠约定。
    ///
    /// 说明：参数用 <see cref="BatchInsertTargetIdentity"/> 而不是 <c>BatchInsertTarget</c>，
    /// 因为后者的构造函数要求活的 COM Document/Table，纯策略测试无法构造；
    /// 具体实现见独立文件 <c>WordBatchInsertPlanPreparationSource</c>。
    /// </summary>
    internal interface IBatchInsertPlanPreparationSource
    {
        bool TryRead(
            BatchInsertTargetIdentity target,
            BatchInsertOptions options,
            out BatchInsertPreparationSnapshot snapshot,
            out string error);
    }
}
