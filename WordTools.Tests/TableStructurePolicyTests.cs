using WordTools.Services;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableStructurePolicyTests
    {
        [Fact]
        public void More_columns_than_requested_is_rejected_not_deleted()
        {
            var result = TableStructurePolicy.Evaluate(4, 2, autoExpansionValidated: true, complex: false);
            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_DELETE_FORBIDDEN", result.Code);
            Assert.False(result.Changed);
        }

        [Fact]
        public void Fewer_columns_are_rejected_when_gate_not_validated()
        {
            var result = TableStructurePolicy.Evaluate(2, 4, autoExpansionValidated: false, complex: false);
            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.Code);
            Assert.False(result.Changed);
        }

        [Fact]
        public void Matching_columns_need_no_change()
        {
            var result = TableStructurePolicy.Evaluate(3, 3, autoExpansionValidated: false, complex: false);
            Assert.True(result.IsSuccess);
            Assert.False(result.Changed);
            Assert.False(TableStructurePolicy.RequiresExpansion(result));
        }

        [Fact]
        public void Fewer_columns_are_allowed_when_gate_validated()
        {
            var result = TableStructurePolicy.Evaluate(2, 4, autoExpansionValidated: true, complex: false);
            Assert.True(result.IsSuccess);
            Assert.False(result.Changed);
            Assert.Equal(2, result.BeforeColumnCount);
            Assert.Equal(4, result.AfterColumnCount);
            Assert.True(TableStructurePolicy.RequiresExpansion(result));
        }

        [Fact]
        public void Complex_structure_is_rejected_before_any_column_change()
        {
            var result = TableStructurePolicy.Evaluate(2, 4, autoExpansionValidated: true, complex: true);
            Assert.False(result.IsSuccess);
            Assert.Equal("COMPLEX_STRUCTURE", result.Code);
        }

        [Fact]
        public void Invalid_target_column_count_is_rejected()
        {
            var result = TableStructurePolicy.Evaluate(2, 0, autoExpansionValidated: true, complex: false);
            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.Code);
        }

        [Fact]
        public void Risk_confirmation_is_only_required_for_row_insertion_or_column_expansion()
        {
            Assert.False(BatchInsertRiskSummary.RequiresConfirmationFor(insertedRowCount: 0, addedColumnCount: 0));
            Assert.True(BatchInsertRiskSummary.RequiresConfirmationFor(insertedRowCount: 1, addedColumnCount: 0));
            Assert.True(BatchInsertRiskSummary.RequiresConfirmationFor(insertedRowCount: 0, addedColumnCount: 1));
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
                requiredColumnCount: 2,
                requiresColumnExpansion: false);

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

        [Fact]
        public void Risk_summary_counts_inserted_rows_and_added_columns()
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
                new[] { new PlannedTableMutation(PlannedTableMutationKind.AddColumns, 0, 2) },
                requiredColumnCount: 4,
                requiresColumnExpansion: true);

            var summary = BatchInsertRiskSummary.FromPlan(
                plan,
                startRow: 4,
                startColumn: 2,
                isContinuation: true,
                currentColumnCount: 2);

            Assert.True(summary.RequiresConfirmation);
            Assert.Equal(2, summary.AddedColumnCount);
            Assert.Equal(1, summary.InsertedImageRowCount);
            Assert.Equal(1, summary.InsertedDescriptionRowCount);
            Assert.Equal(2, summary.InsertedRowCount);
            Assert.Equal(4, summary.TargetColumnCount);
            Assert.Equal(2, summary.CurrentColumnCount);
            Assert.True(summary.IsContinuation);
        }

        [Fact]
        public void Row_format_snapshot_reports_not_captured_when_absent()
        {
            var snapshot = TableRowFormatSnapshot.NotCaptured();
            Assert.False(snapshot.Captured);
        }

        [Fact]
        public void Row_format_snapshot_round_trips_allowed_properties()
        {
            var snapshot = TableRowFormatSnapshot.Create(
                24f,
                Microsoft.Office.Interop.Word.WdRowHeightRule.wdRowHeightExactly,
                1f, 2f, 3f, 4f,
                Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphCenter,
                16777215);

            Assert.True(snapshot.Captured);
            Assert.Equal(24f, snapshot.RowHeight);
            Assert.Equal(1f, snapshot.TopPadding);
            Assert.Equal(4f, snapshot.RightPadding);
            Assert.Equal(16777215, snapshot.ShadingColor);
        }
    }
}
