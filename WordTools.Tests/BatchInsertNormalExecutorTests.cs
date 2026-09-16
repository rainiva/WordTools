using System;
using System.Collections.Generic;
using WordTools.Services;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 普通模式计划执行器的编排顺序与短路行为（发布阻断修复计划 Task 1.2 Step 1/2）。
    ///
    /// 用的是记录型动作替身：断言的是执行器真正调用的顺序与短路点，
    /// 而不是与生产代码无关的常量列表。
    /// </summary>
    public sealed class BatchInsertNormalExecutorTests
    {
        // ------------------------------------------------------------ 夹具

        private static BatchInsertPlan PlanWithAllActionKinds()
        {
            return new BatchInsertPlan(
                rowInsertions: null,
                images: new List<PlannedImagePlacement>
                {
                    new PlannedImagePlacement(1, 1, @"C:\images\01.jpg", 0),
                },
                descriptions: new List<PlannedCellWrite>
                {
                    new PlannedCellWrite(2, 1, "01", PlannedCellWriteKind.Description),
                },
                numberings: new List<PlannedCellWrite>
                {
                    new PlannedCellWrite(2, 1, string.Empty, PlannedCellWriteKind.Numbering),
                },
                naWrites: new List<PlannedCellWrite>
                {
                    new PlannedCellWrite(1, 2, "N/A", PlannedCellWriteKind.NaPlaceholder),
                },
                tableMutations: new List<PlannedTableMutation>
                {
                    new PlannedTableMutation(PlannedTableMutationKind.FixColumnWidth),
                },
                requiredColumnCount: 2);
        }

        private static BatchInsertPreparedRun PreparedWithAllActionKinds()
        {
            return new BatchInsertPreparedRun(
                PlanWithAllActionKinds(),
                new List<BatchInsertPlanningGroup>(),
                new List<(string, string)>(),
                ColumnShape(2),
                columnAction: BatchInsertColumnAction.Keep);
        }

        /// <summary>精确匹配的可信行快照（执行器编排测试只需要一个合法值）。</summary>
        private static TableColumnShapeSnapshot ColumnShape(int columns)
        {
            var widths = new List<float>();
            for (var i = 0; i < columns; i++)
            {
                widths.Add(100f + i);
            }

            return TableColumnShapeSnapshot.FromTrustedRow(
                templateRowIndex: 1, cellWidths: widths, requestedColumns: columns);
        }

        /// <summary>
        /// 纯编排测试不触碰 COM，也不能走 <see cref="BatchInsertContext"/> 的公共构造函数：
        /// 该构造函数的 JIT 需要 Office PIA（office.dll），而 net8 测试宿主没有它。
        /// 这里只创建未初始化的实例，执行器只把上下文原样转交给记录型替身，
        /// 不会解引用任何成员，因此不需要真实状态。
        /// </summary>
        private static BatchInsertContext CreateContext()
        {
            return (BatchInsertContext)System.Runtime.CompilerServices.RuntimeHelpers
                .GetUninitializedObject(typeof(BatchInsertContext));
        }

        private sealed class RecordingNormalPlanActions : IBatchInsertNormalPlanActions
        {
            private readonly string _fatalStep;

            internal RecordingNormalPlanActions(string fatalStep = null)
            {
                _fatalStep = fatalStep;
            }

            internal List<string> Calls { get; } = new List<string>();

            private bool Step(string name, out string error)
            {
                Calls.Add(name);
                if (string.Equals(name, _fatalStep, StringComparison.Ordinal))
                {
                    error = name + " 失败";
                    return false;
                }

                error = null;
                return true;
            }

            public bool ExecuteStructure(BatchInsertContext context, BatchInsertPlan plan, out string error)
            {
                return Step("structure", out error);
            }

            public bool PrepareTargets(BatchInsertContext context, BatchInsertPlan plan, out string error)
            {
                return Step("prepare-targets", out error);
            }

            public void ExecuteImages(BatchInsertContext context, BatchInsertPlan plan)
            {
                Calls.Add("images");
            }

            public bool WriteDescriptions(BatchInsertContext context, BatchInsertPlan plan, out string error)
            {
                return Step("descriptions", out error);
            }

            public bool WriteNumbering(BatchInsertContext context, BatchInsertPlan plan, out string error)
            {
                return Step("numbering", out error);
            }

            public bool WriteNaPlaceholders(BatchInsertContext context, BatchInsertPlan plan, out string error)
            {
                return Step("na-placeholders", out error);
            }

            public bool VerifyPostconditions(BatchInsertContext context, BatchInsertPreparedRun prepared, out string error)
            {
                return Step("postconditions", out error);
            }
        }

        // ------------------------------------------------------------ 顺序与短路

        [Fact]
        public void Execute_orders_structure_before_content()
        {
            var actions = new RecordingNormalPlanActions();
            var executor = new BatchInsertNormalExecutor(actions);

            var succeeded = executor.Execute(CreateContext(), PreparedWithAllActionKinds(), out var fatalError);

            Assert.True(succeeded, fatalError);
            Assert.Equal(
                new[]
                {
                    "structure",
                    "prepare-targets",
                    "images",
                    "descriptions",
                    "numbering",
                    "na-placeholders",
                    "postconditions",
                },
                actions.Calls);
        }

        [Theory]
        [InlineData("structure", 1)]
        [InlineData("prepare-targets", 2)]
        [InlineData("descriptions", 4)]
        [InlineData("numbering", 5)]
        [InlineData("na-placeholders", 6)]
        [InlineData("postconditions", 7)]
        public void Execute_stops_at_the_first_fatal_action(string fatalStep, int expectedCallCount)
        {
            var actions = new RecordingNormalPlanActions(fatalStep);
            var executor = new BatchInsertNormalExecutor(actions);

            var succeeded = executor.Execute(CreateContext(), PreparedWithAllActionKinds(), out var fatalError);

            Assert.False(succeeded);
            Assert.Equal(fatalStep + " 失败", fatalError);
            Assert.Equal(expectedCallCount, actions.Calls.Count);
            Assert.Equal(fatalStep, actions.Calls[actions.Calls.Count - 1]);
        }

        [Fact]
        public void Execute_rejects_missing_context_or_plan()
        {
            var executor = new BatchInsertNormalExecutor(new RecordingNormalPlanActions());

            Assert.False(executor.Execute(null, PreparedWithAllActionKinds(), out var contextError));
            Assert.False(string.IsNullOrEmpty(contextError));

            Assert.False(executor.Execute(CreateContext(), null, out var planError));
            Assert.False(string.IsNullOrEmpty(planError));
        }

        [Fact]
        public void Executor_requires_an_action_boundary()
        {
            Assert.Throws<ArgumentNullException>(() => new BatchInsertNormalExecutor(null));
        }
    }
}
