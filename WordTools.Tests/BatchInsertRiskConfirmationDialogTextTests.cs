using WordTools.Forms;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertRiskConfirmationDialogTextTests
    {
        private static BatchInsertRiskSummary ContinuationSummary()
        {
            return BatchInsertRiskSummary.FromPlan(
                plan: null,
                startRow: 4,
                startColumn: 2,
                isContinuation: true,
                currentColumnCount: 2);
        }

        private static BatchInsertRiskSummary NormalAutoColumnSummary()
        {
            var plan = new WordTools.Services.BatchInsert.Planning.BatchInsertPlan(
                null,
                null,
                null,
                null,
                null,
                new[] { new WordTools.Services.BatchInsert.Planning.PlannedTableMutation(
                    WordTools.Services.BatchInsert.Planning.PlannedTableMutationKind.AddColumns, 0, 2) },
                requiredColumnCount: 4,
                requiresColumnExpansion: true);

            return BatchInsertRiskSummary.FromPlan(
                plan,
                startRow: 2,
                startColumn: 1,
                isContinuation: false,
                currentColumnCount: 2);
        }

        [Fact]
        public void Continuation_body_promises_no_overwrite_and_rollback()
        {
            var text = BatchInsertRiskConfirmationDialog.BuildBodyText(ContinuationSummary());

            Assert.Contains("原有内容不会被覆盖", text);
            Assert.Contains("会撤销本次接续", text);
            Assert.Contains("第 4 行", text);
            Assert.Contains("第 2 格", text);
        }

        [Fact]
        public void Normal_mode_body_does_not_promise_no_overwrite_or_rollback()
        {
            var text = BatchInsertRiskConfirmationDialog.BuildBodyText(NormalAutoColumnSummary());

            // 普通模式沿用既有覆盖规则与「取消保留已成功图片」语义，
            // 不得出现与之一致的相反承诺。
            Assert.DoesNotContain("原有内容不会被覆盖", text);
            Assert.DoesNotContain("撤销本次接续", text);
            Assert.Contains("普通插图规则", text);
            Assert.Contains("保留已经插入成功的图片", text);
        }

        [Fact]
        public void Body_reports_column_expansion_numbers_when_present()
        {
            var summary = NormalAutoColumnSummary();
            var text = BatchInsertRiskConfirmationDialog.BuildBodyText(summary);

            Assert.Equal(2, summary.AddedColumnCount);
            Assert.Contains("从 2 列增加到 4 列", text);
        }

        [Fact]
        public void Body_omits_column_line_when_no_expansion_is_planned()
        {
            var text = BatchInsertRiskConfirmationDialog.BuildBodyText(ContinuationSummary());

            Assert.DoesNotContain("增加到", text);
        }

        [Fact]
        public void Null_summary_produces_empty_body()
        {
            Assert.Equal(string.Empty, BatchInsertRiskConfirmationDialog.BuildBodyText(null));
        }
    }
}
