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

        private static BatchInsertRiskSummary NormalSummary()
        {
            var plan = new WordTools.Services.BatchInsert.Planning.BatchInsertPlan(
                null,
                new[] { new WordTools.Services.BatchInsert.Planning.PlannedImagePlacement(2, 1, @"C:\a\1.jpg", 0) },
                null,
                null,
                null,
                null,
                requiredColumnCount: 2);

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
            var text = BatchInsertRiskConfirmationDialog.BuildBodyText(NormalSummary());

            // 普通模式沿用既有覆盖规则与「取消保留已成功图片」语义，
            // 不得出现与之一致的相反承诺。
            Assert.DoesNotContain("原有内容不会被覆盖", text);
            Assert.DoesNotContain("撤销本次接续", text);
            Assert.Contains("普通插图规则", text);
            Assert.Contains("保留已经插入成功的图片", text);
        }

        /// <summary>
        /// 程序不再改列，因此确认框正文永远不得出现「增加列数」这类承诺。
        /// （正文里那段按 AddedColumnCount 分支的历史文案属于 Phase 8.2 的清理范围，
        /// 这里锁定的是可观察行为：加列已不可能发生，摘要恒为 0 列增量。）
        /// </summary>
        [Fact]
        public void Body_never_reports_a_column_change()
        {
            var summary = NormalSummary();

            Assert.Equal(0, summary.AddedColumnCount);
            Assert.DoesNotContain("增加到", BatchInsertRiskConfirmationDialog.BuildBodyText(summary));
            Assert.DoesNotContain("增加到", BatchInsertRiskConfirmationDialog.BuildBodyText(ContinuationSummary()));
        }

        [Fact]
        public void Null_summary_produces_empty_body()
        {
            Assert.Equal(string.Empty, BatchInsertRiskConfirmationDialog.BuildBodyText(null));
        }
    }
}
