using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using WordTools.Services;
using WordTools.Services.BatchInsert;
using Xunit;
using System;

namespace WordTools.Tests
{
    /// <summary>
    /// V2 Task 10 评审修复 I-4：两种模式的结论字段映射必须只有一个实现。
    ///
    /// 普通模式按故障分类决定 `FatalFailure`，接续模式把「任何未成功」都视为致命；
    /// 这个**判据差异**留在各模式自己手里，而「结论字段来自真实执行期计数」的映射
    /// 与「上下文尚未建立」的兜底属于共同规则，只能有一处代码。
    /// </summary>
    public sealed class BatchInsertModeOutcomeTests
    {
        [Fact]
        public void Public_audit_copies_observations_and_legacy_constructor_keeps_empty_snapshot()
        {
            var source = new List<string> { "R8C2: 8 -> 5" };
            var audit = new BatchInsertRunAudit(null, 2, 2, false, false, null, true, true, true, true,
                observedPassiveNumberingChanges: source);
            source.Clear();
            Assert.Equal(new[] { "R8C2: 8 -> 5" }, audit.ObservedPassiveNumberingChanges);
            Assert.Throws<NotSupportedException>(() => ((IList<string>)audit.ObservedPassiveNumberingChanges).Clear());
            Assert.Empty(new BatchInsertRunAudit(null, 2, 2, false, false, null, false, false, null, false)
                .ObservedPassiveNumberingChanges);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Passive_numbering_observations_are_copied_as_readonly_outcome_snapshot(bool hasChange)
        {
            var context = CreateContext(0, 0, 0, 0, 0, 0);
            context.NumberingBoundary = new BatchInsertNumberingBoundary();
            if (hasChange) context.NumberingBoundary.PassiveChanges.Add("R8C2: 8 -> 5");
            var outcome = BatchInsertModeOutcome.FromContext(context, true, false, null);
            var property = typeof(BatchInsertModeOutcome).GetProperty("ObservedPassiveNumberingChanges", BindingFlags.Instance | BindingFlags.NonPublic);
            Assert.NotNull(property);
            var observations = Assert.IsAssignableFrom<IReadOnlyList<string>>(property.GetValue(outcome));
            context.NumberingBoundary.PassiveChanges.Clear();
            Assert.Equal(hasChange ? new[] { "R8C2: 8 -> 5" } : Array.Empty<string>(), observations);
            var mutableView = Assert.IsAssignableFrom<IList<string>>(observations);
            Assert.True(mutableView.IsReadOnly);
            Assert.Throws<NotSupportedException>(() => mutableView.Add("late change"));
        }

        [Fact]
        public void Outcome_maps_every_counter_from_the_execution_context()
        {
            var context = CreateContext(
                successCount: 7,
                failCount: 2,
                processedCount: 9,
                mergedRowCount: 3,
                insertedOwnedRowCount: 4,
                normalizedOwnedRowCount: 1);

            var outcome = BatchInsertModeOutcome.FromContext(
                context,
                succeeded: false,
                fatalFailure: false,
                error: "部分文件失败");

            Assert.False(outcome.Succeeded);
            Assert.False(outcome.FatalFailure);
            Assert.Equal("部分文件失败", outcome.Error);
            Assert.Equal(7, outcome.SuccessCount);
            Assert.Equal(2, outcome.FailureCount);
            Assert.Equal(9, outcome.ProcessedCount);
            Assert.Equal(3, outcome.MergedCellCount);
            Assert.Equal(4, outcome.InsertedOwnedRowCount);
            Assert.Equal(1, outcome.NormalizedOwnedRowCount);
        }

        [Fact]
        public void Outcome_takes_the_fatality_decision_from_the_mode_instead_of_recomputing_it()
        {
            var context = CreateContext(1, 0, 1, 0, 0, 0);

            Assert.True(BatchInsertModeOutcome.FromContext(context, succeeded: false, fatalFailure: true, error: "结构失败").FatalFailure);
            Assert.False(BatchInsertModeOutcome.FromContext(context, succeeded: true, fatalFailure: false, error: null).FatalFailure);
        }

        [Fact]
        public void A_missing_context_is_fatal_and_must_not_hide_the_original_error()
        {
            var outcome = BatchInsertModeOutcome.FromContext(
                null,
                succeeded: true,
                fatalFailure: false,
                error: "进入段自身出错");

            Assert.False(outcome.Succeeded);
            Assert.True(outcome.FatalFailure);
            Assert.Equal("进入段自身出错", outcome.Error);
            Assert.Equal(0, outcome.SuccessCount);
            Assert.Equal(0, outcome.MergedCellCount);
        }

        /// <summary>
        /// 公共构造函数的 JIT 需要 Office PIA（同 <c>BatchInsertNormalExecutorTests</c> 的说明），
        /// 而这里只关心计数映射，因此创建未初始化实例并补齐只读的合并行列表。
        /// </summary>
        private static BatchInsertContext CreateContext(
            int successCount,
            int failCount,
            int processedCount,
            int mergedRowCount,
            int insertedOwnedRowCount,
            int normalizedOwnedRowCount)
        {
            var context = (BatchInsertContext)RuntimeHelpers.GetUninitializedObject(typeof(BatchInsertContext));
            context.SuccessCount = successCount;
            context.FailCount = failCount;
            context.ProcessedCount = processedCount;
            context.InsertedOwnedRowCount = insertedOwnedRowCount;
            context.NormalizedOwnedRowCount = normalizedOwnedRowCount;
            SetBackingField(context, "MergedCellRows", Enumerable.Range(1, mergedRowCount).ToList());
            return context;
        }

        private static void SetBackingField(object target, string propertyName, object value)
        {
            var field = target.GetType().GetField(
                "<" + propertyName + ">k__BackingField",
                BindingFlags.Instance | BindingFlags.NonPublic);
            Assert.NotNull(field);
            field.SetValue(target, value);
        }
    }
}
