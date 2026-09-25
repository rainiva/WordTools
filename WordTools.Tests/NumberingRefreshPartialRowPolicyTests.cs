using System.Collections.Generic;
using System.Linq;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 计划 Task 2.4 Step 1：部分描述行的编号规则（纯策略，不启动 Word）。
    ///
    /// 规则固定为：
    /// 1. 只有实际存在图片的列才参与编号；
    /// 2. 缺失图片对应的描述格不补写编号；
    /// 3. 编号按行序、列序连续递增（光标之前的格子只计数、不改写由调用方决定）。
    /// </summary>
    public sealed class NumberingRefreshPartialRowPolicyTests
    {
        [Fact]
        public void Partial_row_starting_at_third_column_is_planned_without_touching_earlier_columns()
        {
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 3, 4),
                DescriptionRow(2, null, null, "3. 03", "9. 04"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 4);

            Assert.True(plan.HasImageRows);
            Assert.False(plan.HasStrayNumbering);
            Assert.Equal(2, plan.ParticipatingCellCount);
            Assert.Collection(
                plan.Targets,
                target => AssertTarget(target, row: 2, column: 3, number: 1, needsWrite: true),
                target => AssertTarget(target, row: 2, column: 4, number: 2, needsWrite: true));

            // Task 6 等价集扩展：同一案例的逐操作投影必须与 Targets 语义一致，
            // 前面两列（无图片）不得出现任何操作。
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.WriteText, 2, 3, 1),
                op => AssertOperation(op, NumberingOperationKind.WriteText, 2, 4, 2));
        }

        [Fact]
        public void Description_cells_without_images_never_get_numbers()
        {
            // 第 1、2 列没有图片，即使描述格是空的也不得补写编号。
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 3),
                DescriptionRow(2, null, null, "3. 03", "9. 04"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 4);

            Assert.Single(plan.Targets);
            Assert.Equal(3, plan.Targets[0].ColumnIndex);
            Assert.DoesNotContain(plan.Targets, target => target.ColumnIndex == 1);
            Assert.DoesNotContain(plan.Targets, target => target.ColumnIndex == 2);
        }

        [Fact]
        public void Already_correct_numbers_do_not_need_a_write()
        {
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 3, 4),
                DescriptionRow(2, null, null, "1. 03", "2. 04"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 4);

            Assert.Equal(2, plan.ParticipatingCellCount);
            Assert.Equal(0, plan.PendingWriteCount);
            Assert.All(plan.Targets, target => Assert.False(target.NeedsWrite));

            // Task 6 等价集扩展：纯文本且值已正确 → 两格都是 Skip，不落笔。
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.Skip, 2, 3, 1),
                op => AssertOperation(op, NumberingOperationKind.Skip, 2, 4, 2));
        }

        [Fact]
        public void Missing_number_with_existing_image_is_repaired()
        {
            // 图片存在但描述格被清空 → 属于缺号，必须补写。
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1, 2),
                DescriptionRow(2, null, "2. 02"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.Equal(2, plan.ParticipatingCellCount);
            Assert.Equal(1, plan.PendingWriteCount);
            AssertTarget(plan.Targets[0], row: 2, column: 1, number: 1, needsWrite: true);
            AssertTarget(plan.Targets[1], row: 2, column: 2, number: 2, needsWrite: false);
        }

        [Fact]
        public void Sequence_continues_across_rows_and_columns_in_reading_order()
        {
            // 2 列 × 2 个图片行：行序优先、列序其次 → 1,2 / 3,4
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1, 2),
                DescriptionRow(2, "1. 01", "2. 02"),
                ImageRow(3, 1, 2),
                DescriptionRow(4, "3. 03", "9. 04"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.Equal(4, plan.ParticipatingCellCount);
            Assert.Collection(
                plan.Targets,
                target => AssertTarget(target, 2, 1, 1, false),
                target => AssertTarget(target, 2, 2, 2, false),
                target => AssertTarget(target, 4, 1, 3, false),
                target => AssertTarget(target, 4, 2, 4, true));
        }

        [Fact]
        public void Full_four_column_row_is_planned_as_one_to_four()
        {
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1, 2, 3, 4),
                DescriptionRow(2, "1. 01", "2. 02", "3. 03", "9. 04"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 4);

            Assert.Equal(new[] { 1, 2, 3, 4 }, plan.Targets.Select(target => target.Number).ToArray());
            Assert.Equal(1, plan.PendingWriteCount);
            Assert.Equal(4, plan.Targets[3].ColumnIndex);
        }

        [Fact]
        public void Image_row_without_a_description_row_produces_no_targets()
        {
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1, 2),
                ImageRow(2, 1, 2),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.True(plan.HasImageRows);
            Assert.Empty(plan.Targets);
            Assert.Empty(plan.Operations);
        }

        [Fact]
        public void Table_without_images_is_not_claimed_by_the_planner()
        {
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                DescriptionRow(1, "1. 01", "2. 02"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.False(plan.HasImageRows);
            Assert.Empty(plan.Targets);
        }

        [Fact]
        public void Numbered_cell_without_a_paired_image_marks_stray_numbering()
        {
            // 描述行第 2 列有编号，但图片行第 2 列没有图片 → 属于旧结构清理场景。
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1),
                DescriptionRow(2, "1. 01", "2. 02"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.True(plan.HasStrayNumbering);
        }

        [Fact]
        public void Unreadable_columns_do_not_participate()
        {
            // 合并单元格让第 2 列读不到：该列既不算图片也不算描述格，不产生动作。
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1),
                DescriptionRow(2, "1. 01"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.Single(plan.Targets);
            Assert.Equal(1, plan.Targets[0].ColumnIndex);
        }

        [Fact]
        public void Native_numbering_is_reported_for_the_write_phase()
        {
            var rows = new List<NumberingRefreshRowSnapshot>
            {
                ImageRow(1, 1, 2),
                DescriptionRowNative(2, new[] { 1, 2 }, "1. 01", "3. 02"),
            };

            var plan = NumberingRefreshPlanner.CreatePlan(rows, columnCount: 2);

            Assert.True(plan.HasNativeNumbering);
            Assert.All(plan.Targets, target => Assert.True(target.NativeNumbering));

            // Task 6 等价集扩展：原生编号逐格写入，正确值也不 Skip。
            Assert.Collection(
                plan.Operations,
                op => AssertOperation(op, NumberingOperationKind.WriteNative, 2, 1, 1),
                op => AssertOperation(op, NumberingOperationKind.WriteNative, 2, 2, 2));
        }

        private static void AssertOperation(
            NumberingRefreshOperation operation,
            NumberingOperationKind kind,
            int row,
            int column,
            int? number)
        {
            Assert.Equal(kind, operation.Kind);
            Assert.Equal(row, operation.RowIndex);
            Assert.Equal(column, operation.ColumnIndex);
            Assert.Equal(number, operation.Number);
        }

        private static void AssertTarget(
            NumberingRefreshTarget target,
            int row,
            int column,
            int number,
            bool needsWrite)
        {
            Assert.Equal(row, target.RowIndex);
            Assert.Equal(column, target.ColumnIndex);
            Assert.Equal(number, target.Number);
            Assert.Equal(needsWrite, target.NeedsWrite);
        }

        private static NumberingRefreshRowSnapshot ImageRow(int rowIndex, params int[] imageColumns)
        {
            var cells = new List<NumberingRefreshCellSnapshot>();
            foreach (var column in imageColumns)
            {
                cells.Add(new NumberingRefreshCellSnapshot(column, hasImage: true, leadingNumber: null, nativeNumbering: false));
            }

            return new NumberingRefreshRowSnapshot(rowIndex, cells);
        }

        /// <summary>描述行：第 i 个文本对应第 i 列，null 表示空且无编号。</summary>
        private static NumberingRefreshRowSnapshot DescriptionRow(
            int rowIndex,
            params string[] cells)
        {
            return BuildDescriptionRow(rowIndex, null, cells);
        }

        private static NumberingRefreshRowSnapshot DescriptionRowNative(
            int rowIndex,
            int[] nativeColumns,
            params string[] cells)
        {
            return BuildDescriptionRow(rowIndex, nativeColumns, cells);
        }

        private static NumberingRefreshRowSnapshot BuildDescriptionRow(
            int rowIndex,
            int[] nativeColumns,
            string[] cells)
        {
            var snapshots = new List<NumberingRefreshCellSnapshot>();
            for (var index = 0; index < cells.Length; index++)
            {
                var column = index + 1;
                int? number = null;
                var text = cells[index];
                if (!string.IsNullOrEmpty(text))
                {
                    var dot = text.IndexOf('.');
                    int parsed;
                    if (dot > 0 && int.TryParse(text.Substring(0, dot), out parsed))
                    {
                        number = parsed;
                    }
                }

                var native = nativeColumns != null && nativeColumns.Contains(column);
                snapshots.Add(new NumberingRefreshCellSnapshot(column, hasImage: false, leadingNumber: number, nativeNumbering: native));
            }

            return new NumberingRefreshRowSnapshot(rowIndex, snapshots);
        }
    }
}
