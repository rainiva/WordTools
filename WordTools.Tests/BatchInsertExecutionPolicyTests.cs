using System.Collections.Generic;
using WordTools.Services.BatchInsert;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 列形策略契约（发布阻断修复计划 Task 6.1）。
    ///
    /// 2026-09-16 列数边界变更后不存在「扩列」这一档：
    /// 列数与「每行图片数」不一致就是不一致，两个方向都必须拒绝；
    /// 列形读不出来同样拒绝，并且必须是**另一种**拒绝（提示与后续动作不同）。
    ///
    /// 这些用例刻意走真实的 <see cref="TableColumnShapePolicy"/> 判定，
    /// 而不是直接给枚举赋值：否则「策略层正确、判定层把它喂错」这类缺陷照样能通过。
    /// </summary>
    public sealed class BatchInsertExecutionPolicyTests
    {
        [Fact]
        public void ResolveColumnAction_LessThanRequested_ReturnsRejectMismatch()
        {
            var shape = TableColumnShapePolicy.Classify(
                ReadableRow(cellCount: 2), templateRowIndex: 1, requestedColumns: 4);

            Assert.Equal(TableColumnShapeStatus.Mismatch, shape.Status);
            Assert.Equal(
                BatchInsertColumnAction.RejectMismatch,
                new BatchInsertExecutionPolicy().ResolveColumnAction(shape.Status));
        }

        [Fact]
        public void ResolveColumnAction_GreaterThanRequested_ReturnsRejectMismatch()
        {
            var shape = TableColumnShapePolicy.Classify(
                ReadableRow(cellCount: 4), templateRowIndex: 1, requestedColumns: 2);

            Assert.Equal(TableColumnShapeStatus.Mismatch, shape.Status);
            Assert.Equal(
                BatchInsertColumnAction.RejectMismatch,
                new BatchInsertExecutionPolicy().ResolveColumnAction(shape.Status));
        }

        [Fact]
        public void ResolveColumnAction_Exact_ReturnsKeep()
        {
            foreach (var columns in new[] { 1, 2, 3, 4 })
            {
                var shape = TableColumnShapePolicy.Classify(
                    ReadableRow(columns), templateRowIndex: 1, requestedColumns: columns);

                Assert.Equal(TableColumnShapeStatus.ExactMatch, shape.Status);
                Assert.Equal(
                    BatchInsertColumnAction.Keep,
                    new BatchInsertExecutionPolicy().ResolveColumnAction(shape.Status));
            }
        }

        /// <summary>
        /// 无法判定必须走独立的一档：如果它也返回 RejectMismatch，
        /// 用户会收到「列数与设置不一致」，从而去改「每行图片数」——
        /// 而真正该做的是把光标放到普通、未合并的图片行。
        /// </summary>
        [Fact]
        public void ResolveColumnAction_Undetermined_ReturnsRejectUndetermined()
        {
            var shape = TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonMerged);

            Assert.Equal(
                BatchInsertColumnAction.RejectUndetermined,
                new BatchInsertExecutionPolicy().ResolveColumnAction(shape.Status));
        }

        /// <summary>可信、宽度可读、无合并的普通行信号；网格列数与格数一致，即普通均匀表。</summary>
        private static TableColumnShapeRowSignals ReadableRow(int cellCount)
        {
            var widths = new List<float>(cellCount);
            for (var i = 0; i < cellCount; i++)
            {
                widths.Add(100f + i);
            }

            return new TableColumnShapeRowSignals(
                cellCount: cellCount,
                hasMergeSignal: false,
                hasUnreadableSignal: false,
                widthsReadable: true,
                cellWidths: widths,
                tableGridColumnCount: cellCount);
        }
    }
}
