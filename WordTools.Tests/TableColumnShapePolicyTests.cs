using System.Collections.Generic;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 列形三态判定契约（发布阻断修复计划 Task 6.2 Step 1–2）。
    ///
    /// 可信模板行的条件必须同时成立：行可读、<c>Cells.Count</c> 为 1–4、
    /// 无横向/纵向合并信号、每格宽度可读。任一不成立即 Undetermined——
    /// 「读不出来」绝不能退化成「不匹配」，更不能被当成匹配。
    /// </summary>
    public sealed class TableColumnShapePolicyTests
    {
        // ------------------------------------------------------------ 三态

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Trusted_row_matching_the_request_is_an_exact_match(int columns)
        {
            var snapshot = Classify(Row(columns), requestedColumns: columns);

            Assert.Equal(TableColumnShapeStatus.ExactMatch, snapshot.Status);
            Assert.Equal(columns, snapshot.ActualColumnCount);
            Assert.Equal(1, snapshot.TemplateRowIndex);
            Assert.Equal(columns, snapshot.CellWidths.Count);
            Assert.True(snapshot.IsExactMatch);
            Assert.True(snapshot.HasTrustedTemplate);
            Assert.Equal(string.Empty, snapshot.ReasonCode);
        }

        [Fact]
        public void Trusted_row_with_a_different_column_count_is_a_mismatch()
        {
            var tooFew = Classify(Row(2), requestedColumns: 4);
            Assert.Equal(TableColumnShapeStatus.Mismatch, tooFew.Status);
            Assert.Equal(2, tooFew.ActualColumnCount);
            Assert.False(tooFew.IsExactMatch);
            // 可信行仍然被捕获了：调用方据此给出「差几列」的提示，而不是「读不出来」。
            Assert.True(tooFew.HasTrustedTemplate);

            var tooMany = Classify(Row(4), requestedColumns: 2);
            Assert.Equal(TableColumnShapeStatus.Mismatch, tooMany.Status);
            Assert.Equal(4, tooMany.ActualColumnCount);
        }

        // ------------------------------------------------------------ 单格拓扑

        /// <summary>
        /// 1 个物理格既可能是真单列，也可能是整行合并格；只有整表网格列数能区分两者。
        /// 网格不可读（null）时必须按不可判定处理，绝不退化成「看起来像 1 列」。
        /// </summary>
        [Theory]
        [InlineData(1, 1, false)]
        [InlineData(1, 4, true)]
        [InlineData(1, null, true)]
        [InlineData(2, null, false)]
        public void Single_cell_topology_is_ambiguous_unless_the_grid_proves_one_column(
            int visibleCellCount, int? tableGridColumnCount, bool expected)
        {
            Assert.Equal(
                expected,
                TableColumnShapePolicy.IsSingleCellTopologyAmbiguous(visibleCellCount, tableGridColumnCount));
        }

        /// <summary>
        /// TSG-15 的单元格形态：合并标题行只剩 1 个物理格，坐标与宽度都可读，
        /// 但整表网格是 4 列——必须 Undetermined，绝不允许 ExactMatch 放行写入。
        /// </summary>
        [Fact]
        public void Single_cell_row_on_a_wider_grid_is_undetermined()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(
                    1, hasMergeSignal: false, hasUnreadableSignal: false, widthsReadable: true,
                    cellWidths: Widths(1), tableGridColumnCount: 4),
                requestedColumns: 1);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonSingleCellTopologyAmbiguous, snapshot.ReasonCode);
            Assert.False(snapshot.HasTrustedTemplate);
        }

        /// <summary>网格列数读不出来时失败关闭：单格行一律不可判定。</summary>
        [Fact]
        public void Single_cell_row_with_an_unreadable_grid_is_undetermined()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(
                    1, hasMergeSignal: false, hasUnreadableSignal: false, widthsReadable: true,
                    cellWidths: Widths(1), tableGridColumnCount: null),
                requestedColumns: 1);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonSingleCellTopologyAmbiguous, snapshot.ReasonCode);
        }

        /// <summary>
        /// TSG-16 的绿色对照：整表网格证实就是 1 列时，单格行仍然是可信模板行。
        /// </summary>
        [Fact]
        public void Single_cell_row_on_a_proven_single_column_grid_is_an_exact_match()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(
                    1, hasMergeSignal: false, hasUnreadableSignal: false, widthsReadable: true,
                    cellWidths: Widths(1), tableGridColumnCount: 1),
                requestedColumns: 1);

            Assert.Equal(TableColumnShapeStatus.ExactMatch, snapshot.Status);
            Assert.Equal(1, snapshot.ActualColumnCount);
            Assert.Equal(string.Empty, snapshot.ReasonCode);
        }

        /// <summary>多格行不需要网格信号：既有逐格坐标/合并/宽度信号已经够用。</summary>
        [Fact]
        public void Multi_cell_row_stays_trusted_even_without_a_grid_count()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(
                    2, hasMergeSignal: false, hasUnreadableSignal: false, widthsReadable: true,
                    cellWidths: Widths(2), tableGridColumnCount: null),
                requestedColumns: 2);

            Assert.Equal(TableColumnShapeStatus.ExactMatch, snapshot.Status);
        }

        // ------------------------------------------------------------ 无法判定

        [Fact]
        public void Missing_row_is_undetermined_and_never_guessed()
        {
            var snapshot = TableColumnShapePolicy.Classify(
                signals: null, templateRowIndex: 3, requestedColumns: 4);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Null(snapshot.ActualColumnCount);
            Assert.Equal(TableColumnShapePolicy.ReasonRowNotCaptured, snapshot.ReasonCode);
            Assert.False(snapshot.HasTrustedTemplate);
            Assert.Empty(snapshot.CellWidths);
        }

        [Fact]
        public void Unreadable_row_is_undetermined()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(4, hasMergeSignal: false, hasUnreadableSignal: true, widthsReadable: true, cellWidths: Widths(4)),
                requestedColumns: 4);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonRowUnreadable, snapshot.ReasonCode);
        }

        /// <summary>
        /// 合并行里 <c>Cells.Count</c> 只是物理格数：4 列标题合并成 1 格时会读出 1。
        /// 把它当列数，就会在 1 列表上「精确匹配」并开始写入——这正是必须 fail-closed 的场景。
        /// </summary>
        [Fact]
        public void Merged_row_is_undetermined_even_when_the_count_looks_like_a_match()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(1, hasMergeSignal: true, hasUnreadableSignal: false, widthsReadable: true, cellWidths: Widths(1)),
                requestedColumns: 1);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonMerged, snapshot.ReasonCode);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(5)]
        [InlineData(9)]
        public void Cell_count_outside_one_to_four_is_undetermined(int cellCount)
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(cellCount, false, false, widthsReadable: true, cellWidths: Widths(cellCount)),
                requestedColumns: 4);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonCellCountOutOfRange, snapshot.ReasonCode);
        }

        [Fact]
        public void Unreadable_widths_are_undetermined()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(3, false, false, widthsReadable: false, cellWidths: new List<float>()),
                requestedColumns: 3);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonWidthUnreadable, snapshot.ReasonCode);
        }

        /// <summary>宽度数量与格数不一致同样不可信：恢复新行列形时宽度是唯一的继承来源。</summary>
        [Fact]
        public void Width_count_mismatch_is_undetermined()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(3, false, false, widthsReadable: true, cellWidths: Widths(2)),
                requestedColumns: 3);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonWidthUnreadable, snapshot.ReasonCode);
        }

        /// <summary>合并与不可读同时出现时优先报不可读：读不到就没法证明它是不是合并。</summary>
        [Fact]
        public void Unreadable_wins_over_merge()
        {
            var snapshot = Classify(
                new TableColumnShapeRowSignals(2, hasMergeSignal: true, hasUnreadableSignal: true, widthsReadable: false, cellWidths: new List<float>()),
                requestedColumns: 2);

            Assert.Equal(TableColumnShapeStatus.Undetermined, snapshot.Status);
            Assert.Equal(TableColumnShapePolicy.ReasonRowUnreadable, snapshot.ReasonCode);
        }

        // ------------------------------------------------------------ 不可变事实

        [Fact]
        public void Trusted_row_keeps_the_widths_it_was_captured_with()
        {
            var widths = new List<float> { 120.5f, 80.25f, 60f };

            var snapshot = TableColumnShapeSnapshot.FromTrustedRow(
                templateRowIndex: 4, cellWidths: widths, requestedColumns: 3);

            Assert.Equal(4, snapshot.TemplateRowIndex);
            Assert.Equal(new[] { 120.5f, 80.25f, 60f }, snapshot.CellWidths);
        }

        [Fact]
        public void Trusted_row_without_widths_is_rejected()
        {
            Assert.Throws<System.ArgumentException>(() => TableColumnShapeSnapshot.FromTrustedRow(
                templateRowIndex: 1, cellWidths: new List<float>(), requestedColumns: 2));
        }

        // ------------------------------------------------------------ 夹具

        private static TableColumnShapeSnapshot Classify(
            TableColumnShapeRowSignals signals, int requestedColumns)
        {
            return TableColumnShapePolicy.Classify(signals, templateRowIndex: 1, requestedColumns: requestedColumns);
        }

        private static TableColumnShapeRowSignals Row(int cellCount)
        {
            // 夹具描述「整表网格与该行格数一致」的普通均匀表；
            // 单格 + 更宽网格的歧义场景由上面的专项用例显式构造。
            return new TableColumnShapeRowSignals(
                cellCount, hasMergeSignal: false, hasUnreadableSignal: false, widthsReadable: true,
                cellWidths: Widths(cellCount), tableGridColumnCount: cellCount);
        }

        private static List<float> Widths(int count)
        {
            var widths = new List<float>(count);
            for (var i = 0; i < count; i++)
            {
                widths.Add(100f + i);
            }

            return widths;
        }
    }
}
