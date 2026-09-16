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

        /// <summary>
        /// 发布阻断修复计划 Task 8.2 Step 2：风险正文只说明**真实会发生**的写操作。
        /// 程序不再增删列，因此需要先保存文档的是「接续要新增图片行」这一种情况。
        /// </summary>
        [Fact]
        public void Continuation_body_announces_the_new_rows_and_never_a_column_change()
        {
            var summary = ContinuationWithInsertedRowsSummary();
            var text = BatchInsertRiskConfirmationDialog.BuildBodyText(summary);

            Assert.Equal(1, summary.InsertedImageRowCount);
            Assert.Contains("需要在当前表格中新增图片行", text);
            Assert.Contains("按当前普通图片行的列数和宽度创建", text);
            Assert.Contains("如果无法安全创建，将停止并恢复文档", text);
            Assert.Contains("请先保存文档", text);
            Assert.DoesNotContain("插件将新增", text);
        }

        /// <summary>任何模式下都不得再向用户承诺一件程序永远不会做的事。</summary>
        [Fact]
        public void Risk_body_never_mentions_a_column_change_in_any_mode()
        {
            var bodies = new[]
            {
                BatchInsertRiskConfirmationDialog.BuildBodyText(NormalSummary()),
                BatchInsertRiskConfirmationDialog.BuildBodyText(ContinuationSummary()),
                BatchInsertRiskConfirmationDialog.BuildBodyText(ContinuationWithInsertedRowsSummary()),
            };

            foreach (var text in bodies)
            {
                Assert.DoesNotContain("增加表格列数", text);
                Assert.DoesNotContain("列增加到", text);
                Assert.DoesNotContain("增加列", text.Replace("新增图片行", string.Empty));
            }
        }

        private static BatchInsertRiskSummary ContinuationWithInsertedRowsSummary()
        {
            var plan = new WordTools.Services.BatchInsert.Planning.BatchInsertPlan(
                new[] { new WordTools.Services.BatchInsert.Planning.PlannedRowInsertion(5, WordTools.Services.BatchInsert.Planning.PlannedRowKind.ImageRow) },
                new[] { new WordTools.Services.BatchInsert.Planning.PlannedImagePlacement(4, 2, @"C:\a\1.jpg", 0) },
                null,
                null,
                null,
                null,
                requiredColumnCount: 2);

            return BatchInsertRiskSummary.FromPlan(
                plan,
                startRow: 4,
                startColumn: 2,
                isContinuation: true,
                currentColumnCount: 2);
        }

        [Fact]
        public void Null_summary_produces_empty_body()
        {
            Assert.Equal(string.Empty, BatchInsertRiskConfirmationDialog.BuildBodyText(null));
        }
    }
}
