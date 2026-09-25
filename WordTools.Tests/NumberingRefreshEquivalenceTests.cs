using System.Collections.Generic;
using WordTools.Services.Numbering;
using WordTools.Tests.Fixtures;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 编号刷新等价集（V2 计划 Task 6）：逐操作序列断言。
    ///
    /// 覆盖矩阵（planner 纯函数侧；regex 快路径 / InlineShapes 慢路径的真实分歧由
    /// automation 真 Word 层 committed-RED 保留，不在此处用假对象模拟 Word 语义）：
    /// - 纯文本编号（无图片）→ planner 不认领，Operations 为空；
    /// - 原生列表 / SEQ 域 → WriteNative，且计划含原生时正确值也强制逐格写入；
    /// - 图片行 / 描述行 → WriteText / Skip，锁定行列、编号与理由；
    /// - 孤立编号 → Clear（同时 HasStrayNumbering=true，调用方回退旧路径）；
    /// - 合并单元格 / 缺列（描述侧不可读）→ Failure；
    /// - 从光标刷新 → planner 不感知光标，光标前行为原样进入操作序列（跳过由调用方过滤）；
    /// - 取消 → 纯函数无取消语义，重复调用输出一致（旧路径无取消属分歧事实，见台账）；
    /// - COM 读取失败 → null 行忽略、配对要求相邻行，绝不猜测。
    ///
    /// 禁止只断言最终计数：每个案例固定目标行列、操作类型与失败策略。
    /// </summary>
    public sealed class NumberingRefreshEquivalenceTests
    {
        // 操作理由为契约的一部分：Task 7 的唯一执行器与告警文案直接消费这些字符串。
        private const string SkipAlreadyCorrect = "当前编号已是目标值";
        private const string ClearStrayNumbering = "孤立编号：无配对图片，按旧结构清理";
        private const string FailureUnreadableCell = "描述格不可读：合并单元格或缺列";

        [Fact]
        public void PlainTextTableWithoutImagesProducesNoOperations()
        {
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.PlainTextWithoutImages().Rows, columnCount: 2);

            Assert.False(plan.HasImageRows);
            Assert.False(plan.HasStrayNumbering);
            Assert.Empty(plan.Operations);
        }

        [Fact]
        public void EmptyDescriptionCellsAreWrittenAsTextNumbersInColumnOrder()
        {
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.ImageRowWithEmptyDescriptions().Rows, columnCount: 2);

            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.WriteText, row: 2, column: 1, number: 1, reason: null),
                op => AssertOperation(op, NumberingOperationKind.WriteText, row: 2, column: 2, number: 2, reason: null));
        }

        [Fact]
        public void AlreadyCorrectTextNumbersAreSkippedWithoutWriting()
        {
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.AlreadyCorrectTextNumbers().Rows, columnCount: 2);

            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 1, number: 1, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 2, number: 2, reason: SkipAlreadyCorrect));
        }

        [Fact]
        public void NativeCellInPlanForcesEveryParticipatingCellToBeWrittenNatively()
        {
            // 取证（automation AC-EQ-NATIVE，2026-09-25）：Mixed 计划下 ExecuteRefreshPlan
            // 为所有 pending 格创建 NativeNumberingWriteSession，NumberingWriteService.UpdateCellNumber
            // 对非原生格也走 SetNativeCellNumber —— 文本格会被转换为原生列表。
            // 因此计划含任一原生格时，全部写入操作都是 WriteNative（正确值也不 Skip）。
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.NativeAndTextMixed().Rows, columnCount: 2);

            Assert.True(plan.HasNativeNumbering);
            Assert.Equal(0, plan.PendingWriteCount);
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.WriteNative, row: 2, column: 1, number: 1, reason: null),
                op => AssertOperation(op, NumberingOperationKind.WriteNative, row: 2, column: 2, number: 2, reason: null));
        }

        [Fact]
        public void StrayNumberWithoutPairedImageIsProjectedAsClear()
        {
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.StrayNumberingCell().Rows, columnCount: 2);

            Assert.True(plan.HasStrayNumbering);
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 1, number: 1, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.Clear, row: 2, column: 2, number: null, reason: ClearStrayNumbering));
        }

        [Fact]
        public void UnreadableDescriptionCellUnderAnImageIsProjectedAsFailure()
        {
            // 描述格读不到（合并单元格/缺列）但图片在位：现运行期写入会 COM 异常并
            // RecordFailure —— 投影为 Failure，编号仍占位递增，不得静默跳过。
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.UnreadableDescriptionCell().Rows, columnCount: 2);

            Assert.Equal(2, plan.ParticipatingCellCount);
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 1, number: 1, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.Failure, row: 2, column: 2, number: 2, reason: FailureUnreadableCell));
        }

        [Fact]
        public void AdjacentImageRowsOnlyPlanThePairedDescriptionRow()
        {
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.AdjacentImageRows().Rows, columnCount: 2);

            Assert.False(plan.HasStrayNumbering);
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 3, column: 1, number: 1, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.WriteText, row: 3, column: 2, number: 2, reason: null));
        }

        [Fact]
        public void PlannerIsCursorAgnosticAndRowsBeforeCursorStillEnterTheSequence()
        {
            // 「从光标刷新」的过滤属于调用方（scanStart），纯函数输出与光标无关：
            // 第 2 行（光标之前）依然出现在操作序列里，序号全局连续。
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.RefreshFromCursorRowsBeforeCursorIncluded().Rows, columnCount: 2);

            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 1, number: 1, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 2, number: 2, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.WriteText, row: 4, column: 1, number: 3, reason: null),
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 4, column: 2, number: 4, reason: SkipAlreadyCorrect));
        }

        [Fact]
        public void CancelHasNoMeaningForThePurePlannerAndOutputIsDeterministic()
        {
            // 取消不是 planner 的输入：同一快照重复规划必须逐操作一致。
            // （旧路径无取消处理——regex/慢速路径同样不响应取消，该分歧事实登记在迁移台账。）
            var fixture = NumberingRefreshCases.RefreshFromCursorRowsBeforeCursorIncluded();
            var first = NumberingRefreshPlanner.CreatePlan(fixture.Rows, columnCount: fixture.ColumnCount);
            var second = NumberingRefreshPlanner.CreatePlan(fixture.Rows, columnCount: fixture.ColumnCount);

            Assert.Equal(first.Operations.Count, second.Operations.Count);
            for (var i = 0; i < first.Operations.Count; i++)
            {
                Assert.Equal(first.Operations[i].Kind, second.Operations[i].Kind);
                Assert.Equal(first.Operations[i].RowIndex, second.Operations[i].RowIndex);
                Assert.Equal(first.Operations[i].ColumnIndex, second.Operations[i].ColumnIndex);
                Assert.Equal(first.Operations[i].Number, second.Operations[i].Number);
                Assert.Equal(first.Operations[i].Reason, second.Operations[i].Reason);
            }
        }

        [Fact]
        public void NullRowInSnapshotIsIgnoredAndNoCrossRowGuessingHappens()
        {
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.RowMissingFromSnapshot().Rows, columnCount: 2);

            Assert.True(plan.HasImageRows);
            Assert.False(plan.HasStrayNumbering);
            Assert.Empty(plan.Targets);
            Assert.Empty(plan.Operations);
        }

        [Fact]
        public void ColumnCountBeyondSnapshotDoesNotInventOperations()
        {
            // 「缺列」：columnCount 大于快照实际列数时，读不到的列既不算图片也不产生操作。
            var plan = NumberingRefreshPlanner.CreatePlan(
                NumberingRefreshCases.AlreadyCorrectTextNumbers().Rows, columnCount: 4);

            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 1, number: 1, reason: SkipAlreadyCorrect),
                op => AssertOperation(op, NumberingOperationKind.Skip, row: 2, column: 2, number: 2, reason: SkipAlreadyCorrect));
        }

        private static void AssertOperation(
            NumberingRefreshOperation operation,
            NumberingOperationKind kind,
            int row,
            int column,
            int? number,
            string reason)
        {
            Assert.Equal(kind, operation.Kind);
            Assert.Equal(row, operation.RowIndex);
            Assert.Equal(column, operation.ColumnIndex);
            Assert.Equal(number, operation.Number);
            Assert.Equal(reason, operation.Reason);
        }
    }
}
