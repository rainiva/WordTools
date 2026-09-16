using System.Collections.Generic;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 「操作自有新行」列形恢复的判定契约（发布阻断修复计划 Task 7.2 Step 2）。
    ///
    /// 允许恢复的形态只有两种：已经是 N 列（只验证），或恰好 1 个空白无保护对象的单元格
    /// （按可信模板拆分并恢复宽度）。其他形态一律失败——这正是「唯一例外」的边界，
    /// 放宽它等于重新引入「程序替用户改表」。
    ///
    /// 真实 Word 侧的同一算法由 TSG-10..TSG-12 证明；这里是它的纯策略层。
    /// </summary>
    public sealed class InsertedRowShapePolicyTests
    {
        // ------------------------------------------------------------ 允许的两种形态

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Row_already_matching_the_template_is_only_verified(int columns)
        {
            string reason;
            var decision = InsertedRowShapePolicy.Decide(
                physicalCellCount: columns,
                expectedColumns: columns,
                blankAndUnprotected: true,
                out reason);

            Assert.Equal(InsertedRowShapeDecision.VerifyOnly, decision);
            Assert.Null(reason);
        }

        [Theory]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void One_safe_blank_cell_is_split_and_restored(int columns)
        {
            string reason;
            var decision = InsertedRowShapePolicy.Decide(
                physicalCellCount: 1,
                expectedColumns: columns,
                blankAndUnprotected: true,
                out reason);

            Assert.Equal(InsertedRowShapeDecision.SplitAndRestore, decision);
            Assert.Null(reason);
        }

        // ------------------------------------------------------------ 必须失败的形态

        /// <summary>
        /// 2–3 个异常格意味着更复杂的横向/纵向合并：逐格推断列边界已经超出安全范围，
        /// 必须失败而不是「尽量补齐」。
        /// </summary>
        [Theory]
        [InlineData(2, 4)]
        [InlineData(3, 4)]
        [InlineData(2, 3)]
        [InlineData(5, 4)]
        [InlineData(0, 4)]
        public void Unexpected_cell_counts_are_rejected(int physicalCellCount, int expectedColumns)
        {
            string reason;
            var decision = InsertedRowShapePolicy.Decide(
                physicalCellCount, expectedColumns, blankAndUnprotected: true, out reason);

            Assert.Equal(InsertedRowShapeDecision.Reject, decision);
            Assert.Equal(InsertedRowShapePolicy.ReasonUnsupportedCellCount, reason);
        }

        [Theory]
        [InlineData(1, 4)]
        [InlineData(4, 4)]
        public void Content_or_protected_objects_block_the_recovery(int physicalCellCount, int expectedColumns)
        {
            string reason;
            var decision = InsertedRowShapePolicy.Decide(
                physicalCellCount, expectedColumns, blankAndUnprotected: false, out reason);

            Assert.Equal(InsertedRowShapeDecision.Reject, decision);
            Assert.Equal(InsertedRowShapePolicy.ReasonNotBlankOrProtected, reason);
        }

        /// <summary>没有可信模板就拒绝：不按整表平均宽度猜列形。</summary>
        [Theory]
        [InlineData(0)]
        [InlineData(5)]
        [InlineData(-1)]
        public void A_missing_or_out_of_range_template_is_rejected(int expectedColumns)
        {
            string reason;
            var decision = InsertedRowShapePolicy.Decide(
                physicalCellCount: 1, expectedColumns: expectedColumns, blankAndUnprotected: true, out reason);

            Assert.Equal(InsertedRowShapeDecision.Reject, decision);
            Assert.Equal(InsertedRowShapePolicy.ReasonNoTrustedTemplate, reason);
        }

        /// <summary>「已经 N 列」也不能带着内容通过：新行本应是空白行。</summary>
        [Fact]
        public void A_matching_row_that_is_not_blank_is_rejected()
        {
            string reason;
            var decision = InsertedRowShapePolicy.Decide(
                physicalCellCount: 4, expectedColumns: 4, blankAndUnprotected: false, out reason);

            Assert.Equal(InsertedRowShapeDecision.Reject, decision);
            Assert.Equal(InsertedRowShapePolicy.ReasonNotBlankOrProtected, reason);
        }

        // ------------------------------------------------------------ 宽度容差

        [Fact]
        public void Widths_within_the_documented_tolerance_pass()
        {
            var expected = new List<float> { 150f, 110f, 80f, 60f };
            // 每格都在 0.5 pt 内，且四格累计 0.7 pt 仍在整行 1.0 pt 容差内。
            var actual = new List<float> { 150.3f, 109.8f, 80.1f, 59.9f };

            Assert.Null(InsertedRowShapePolicy.WidthToleranceViolation(expected, actual));
        }

        [Fact]
        public void A_single_cell_beyond_the_per_cell_tolerance_fails()
        {
            var expected = new List<float> { 150f, 110f };
            var actual = new List<float> { 150f, 110.6f };

            var violation = InsertedRowShapePolicy.WidthToleranceViolation(expected, actual);

            Assert.NotNull(violation);
            Assert.Contains("2", violation);
        }

        /// <summary>每格都在容差内、但整行累计超限时同样失败。</summary>
        [Fact]
        public void A_row_whose_total_drift_exceeds_the_limit_fails()
        {
            var expected = new List<float> { 100f, 100f, 100f, 100f };
            var actual = new List<float> { 100.4f, 100.4f, 100.4f, 100.4f };

            var violation = InsertedRowShapePolicy.WidthToleranceViolation(expected, actual);

            Assert.NotNull(violation);
            Assert.Contains("整行宽度偏差", violation);
        }

        [Fact]
        public void A_width_count_mismatch_fails()
        {
            var violation = InsertedRowShapePolicy.WidthToleranceViolation(
                new List<float> { 100f, 100f, 100f }, new List<float> { 100f, 100f });

            Assert.NotNull(violation);
        }

        // ------------------------------------------------------------ 结果类型

        [Fact]
        public void A_rejected_result_carries_a_fixed_code_and_the_owned_rows()
        {
            var owned = new List<int> { 5, 6 };
            var result = InsertedRowShapeResult.Reject(
                InsertedRowShapePolicy.ReasonOwnershipViolated, "越界", owned);

            Assert.False(result.IsSuccess);
            Assert.Equal("ROW_SHAPE_OWNERSHIP_VIOLATED", result.Code);
            Assert.Equal(new[] { 5, 6 }, result.OwnedRowIndices);
        }

        [Fact]
        public void A_successful_result_reports_which_disposition_was_used()
        {
            var inherited = InsertedRowShapeResult.Success(
                InsertedRowShapeDisposition.InheritedMatch, new List<int> { 7 });
            var normalized = InsertedRowShapeResult.Success(
                InsertedRowShapeDisposition.NormalizedOwnedRow, new List<int> { 7 });

            Assert.True(inherited.IsSuccess);
            Assert.Equal(InsertedRowShapeDisposition.InheritedMatch, inherited.Disposition);
            Assert.Equal(string.Empty, inherited.Code);
            Assert.Equal(InsertedRowShapeDisposition.NormalizedOwnedRow, normalized.Disposition);
        }
    }
}
