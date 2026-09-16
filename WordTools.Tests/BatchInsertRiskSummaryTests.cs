using WordTools.Services;
using WordTools.Services.BatchInsert.Planning;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 高风险确认摘要（发布阻断修复计划 Task 6.1）。
    ///
    /// 2026-09-16 列数边界变更后，「列数增加」不再是可能的结构变更，
    /// 因此风险确认只由「需要插入新行」触发。
    /// </summary>
    public sealed class BatchInsertRiskSummaryTests
    {
        [Fact]
        public void Risk_confirmation_is_required_only_when_rows_are_inserted()
        {
            Assert.False(BatchInsertRiskSummary.RequiresConfirmationFor(insertedRowCount: 0));
            Assert.True(BatchInsertRiskSummary.RequiresConfirmationFor(insertedRowCount: 1));
            Assert.True(BatchInsertRiskSummary.RequiresConfirmationFor(insertedRowCount: 4));
        }

        [Fact]
        public void Risk_summary_reports_zero_structure_changes_for_a_plain_normal_plan()
        {
            var plan = new BatchInsertPlan(
                null,
                new[] { new PlannedImagePlacement(2, 1, @"C:\a\1.jpg", 0) },
                null,
                null,
                null,
                null,
                requiredColumnCount: 2);

            var summary = BatchInsertRiskSummary.FromPlan(
                plan,
                startRow: 2,
                startColumn: 1,
                isContinuation: false,
                currentColumnCount: 2);

            Assert.False(summary.RequiresConfirmation);
            Assert.Equal(0, summary.AddedColumnCount);
            Assert.Equal(0, summary.InsertedRowCount);
            Assert.Equal(1, summary.ImageCount);
            Assert.Equal(2, summary.StartRow);
            Assert.Equal(1, summary.StartColumn);
            Assert.False(summary.IsContinuation);
        }

        /// <summary>
        /// 加列已不可能发生：即使计划要求 4 列，摘要也必须报告 0 列增量，
        /// 否则确认框会向用户承诺一件程序永远不会做的事。
        /// </summary>
        [Fact]
        public void Risk_summary_counts_inserted_rows_and_never_claims_a_column_change()
        {
            var plan = new BatchInsertPlan(
                new[]
                {
                    new PlannedRowInsertion(5, PlannedRowKind.ImageRow),
                    new PlannedRowInsertion(5, PlannedRowKind.DescriptionRow),
                },
                new[] { new PlannedImagePlacement(4, 2, @"C:\a\1.jpg", 0) },
                null,
                null,
                null,
                null,
                requiredColumnCount: 4);

            var summary = BatchInsertRiskSummary.FromPlan(
                plan,
                startRow: 4,
                startColumn: 2,
                isContinuation: true,
                currentColumnCount: 2);

            Assert.True(summary.RequiresConfirmation);
            Assert.Equal(0, summary.AddedColumnCount);
            Assert.Equal(1, summary.InsertedImageRowCount);
            Assert.Equal(1, summary.InsertedDescriptionRowCount);
            Assert.Equal(2, summary.InsertedRowCount);
            Assert.Equal(4, summary.TargetColumnCount);
            Assert.Equal(2, summary.CurrentColumnCount);
            Assert.True(summary.IsContinuation);
        }
    }
}
