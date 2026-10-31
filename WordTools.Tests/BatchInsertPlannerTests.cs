using System.Collections.Generic;
using System.Linq;
using WordTools.Services;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertPlannerTests
    {
        private const string TargetDocumentKey = "doc-planner";

        [Fact]
        public void Relative_display_title_does_not_change_folder_name_description()
        {
            var group = new BatchInsertPlanningGroup(@"workshop\73-XP770-2",
                new[] { @"C:\images\a.jpg" }, true, "73-XP770-2");
            var input = new BatchInsertPlanningInput(
                BatchInsertOptions.Create(2, false, 30f, BatchDescriptionMode.FolderName),
                Target(2, 1), new[] { EmptyRow(2, 2) }, new[] { group },
                TableColumnShapeStatus.ExactMatch, tableUsesFixedColumnWidth: true);
            var result = BatchInsertPlanner.CreatePlan(input);
            Assert.True(result.IsSuccess);
            Assert.Equal("XP770-2", Assert.Single(result.Plan.Descriptions).Value);
        }

        // ------------------------------------------------------------ 测试夹具

        private static TableRowSnapshot Row(int rowIndex, params TableCellContentKind[] kinds)
        {
            var cells = new List<TableCellSnapshot>();
            for (int i = 0; i < kinds.Length; i++)
            {
                cells.Add(new TableCellSnapshot(rowIndex, i + 1, kinds[i], string.Empty));
            }

            return new TableRowSnapshot(rowIndex, cells);
        }

        [Fact]
        public void Empty_template_plan_has_explicit_cleanup_without_auto_numbering()
        {
            var plan = BatchInsertPlanner.CreatePlan(
                NormalInput(2, 3, 2, BatchDescriptionMode.Manual, createTitleRow: true)).Plan;
            var targets = plan.NumberingCleanupTargets;
            Assert.Equal(9, targets.Count);
            Assert.Equal(2, targets.Count(x => x.Role == PlannedNumberingCellRole.Title));
            Assert.Equal(3, targets.Count(x => x.Role == PlannedNumberingCellRole.Image));
            Assert.Equal(3, targets.Count(x => x.Role == PlannedNumberingCellRole.Description));
            Assert.Single(targets, x => x.Role == PlannedNumberingCellRole.NaPlaceholder);
            Assert.DoesNotContain(targets, x => x.RowIndex < 2);
            Assert.DoesNotContain(targets, x => x.RowIndex == 6 && x.ColumnIndex == 2);
            Assert.Equal(new[] { 1, 2 }, targets.Where(x => x.Role == PlannedNumberingCellRole.Title).Select(x => x.ColumnIndex));
            Assert.True(plan.HasAnyWrite);
            Assert.Equal(6, plan.MaxTargetRow);
            Assert.DoesNotContain(plan.TableMutations, x => x.Kind == PlannedTableMutationKind.ClearNumbering);
        }

        [Fact]
        public void Cleanup_targets_are_readonly_and_description_numbering_is_deduplicated()
        {
            var descriptions = new List<PlannedCellWrite> { new PlannedCellWrite(4, 1, "text", PlannedCellWriteKind.Description) };
            var plan = new BatchInsertPlan(null, null, descriptions,
                new[] { new PlannedCellWrite(4, 1, "1", PlannedCellWriteKind.Numbering) }, null, null, 2);
            descriptions.Clear();
            var target = Assert.Single(plan.NumberingCleanupTargets);
            Assert.Equal(PlannedNumberingCellRole.Description, target.Role);
            Assert.Equal(4, plan.MaxTargetRow);
            Assert.Throws<System.NotSupportedException>(() =>
                ((IList<PlannedNumberingCleanup>)plan.NumberingCleanupTargets).Clear());
        }

        [Fact]
        public void Cleanup_rejects_mutually_exclusive_cell_roles()
        {
            Assert.Throws<System.ArgumentException>(() => new BatchInsertPlan(null,
                new[] { new PlannedImagePlacement(2, 1, "a.jpg", 0) },
                new[] { new PlannedCellWrite(2, 1, "text", PlannedCellWriteKind.Description) },
                null, null, null, 2));
        }

        [Fact]
        public void No_description_cleanup_does_not_create_description_rows()
        {
            var plan = BatchInsertPlanner.CreatePlan(NormalInput(2, 3, 2)).Plan;
            Assert.Empty(plan.Descriptions);
            Assert.Equal(0, plan.InsertedDescriptionRowCount);
            Assert.Equal(4, plan.NumberingCleanupTargets.Count);
            Assert.DoesNotContain(plan.NumberingCleanupTargets, x => x.Role == PlannedNumberingCellRole.Description);
        }

        [Fact]
        public void Continuation_cleanup_excludes_existing_preceding_columns()
        {
            var plan = BatchInsertPlanner.CreatePlan(ContinuationInput(2, 2, 1, 2,
                ImageRowWithGap(1, 2, 2), BatchDescriptionMode.Manual)).Plan;
            Assert.Equal(2, plan.NumberingCleanupTargets.Count);
            Assert.All(plan.NumberingCleanupTargets, x => Assert.Equal(2, x.ColumnIndex));
        }

        private static TableRowSnapshot ImageRow(int rowIndex, int columnCount)
        {
            var kinds = new TableCellContentKind[columnCount];
            for (int i = 0; i < columnCount; i++)
            {
                kinds[i] = TableCellContentKind.InlineImage;
            }

            return Row(rowIndex, kinds);
        }

        private static TableRowSnapshot EmptyRow(int rowIndex, int columnCount)
        {
            var kinds = new TableCellContentKind[columnCount];
            for (int i = 0; i < columnCount; i++)
            {
                kinds[i] = TableCellContentKind.Empty;
            }

            return Row(rowIndex, kinds);
        }

        /// <summary>
        /// 一条「已有图片行」：起始列左侧是图片，起始列及其右侧是空白格。
        /// startColumn 为 1 时即整行空白的图片行。
        /// </summary>
        private static TableRowSnapshot ImageRowWithGap(int rowIndex, int columnCount, int startColumn)
        {
            var kinds = new TableCellContentKind[columnCount];
            for (int i = 0; i < columnCount; i++)
            {
                kinds[i] = i + 1 < startColumn
                    ? TableCellContentKind.InlineImage
                    : TableCellContentKind.Empty;
            }

            return Row(rowIndex, kinds);
        }

        private static BatchInsertTargetIdentity Target(int rowIndex, int columnIndex)
        {
            return new BatchInsertTargetIdentity(TargetDocumentKey, 100, 900, rowIndex, columnIndex, 220);
        }

        private static BatchInsertPlanningInput NormalInput(
            int imagesPerRow,
            int fileCount,
            int columnCount,
            BatchDescriptionMode mode = BatchDescriptionMode.None,
            bool createTitleRow = false,
            bool fixedColumnWidth = true)
        {
            var files = new List<string>();
            for (int i = 0; i < fileCount; i++)
            {
                files.Add(@"C:\images\" + (i + 1).ToString("00") + ".jpg");
            }

            var groups = new List<BatchInsertPlanningGroup>
            {
                new BatchInsertPlanningGroup("root", files, createTitleRow),
            };

            var options = BatchInsertOptions.Create(imagesPerRow, false, 30f, mode);
            var rows = new List<TableRowSnapshot> { EmptyRow(2, columnCount) };

            return new BatchInsertPlanningInput(
                options,
                Target(2, 1),
                rows,
                groups,
                Shape(columnCount, imagesPerRow),
                tableUsesFixedColumnWidth: fixedColumnWidth);
        }

        /// <summary>
        /// 列形三态的最小夹具：0 表示读不出来（Undetermined），与请求一致即 ExactMatch，
        /// 否则 Mismatch。计划器只消费三态事实，不再自己读表格列数。
        /// </summary>
        private static TableColumnShapeStatus Shape(int columnCount, int requestedColumns)
        {
            if (columnCount < 1)
            {
                return TableColumnShapeStatus.Undetermined;
            }

            return columnCount == requestedColumns
                ? TableColumnShapeStatus.ExactMatch
                : TableColumnShapeStatus.Mismatch;
        }

        private static BatchInsertPlanningInput ContinuationInput(
            int imagesPerRow,
            int startColumn,
            int fileCount,
            int columnCount,
            TableRowSnapshot targetRow,
            BatchDescriptionMode mode = BatchDescriptionMode.None,
            IReadOnlyList<TableRowSnapshot> extraRows = null,
            bool appendDescriptionRow = true)
        {
            var files = new List<string>();
            for (int i = 0; i < fileCount; i++)
            {
                files.Add(@"C:\images\" + (i + 1).ToString("00") + ".jpg");
            }

            var groups = new List<BatchInsertPlanningGroup>
            {
                new BatchInsertPlanningGroup("selected", files, false),
            };

            var options = BatchInsertOptions.Create(imagesPerRow, true, 30f, mode);
            var rows = new List<TableRowSnapshot>();
            for (int i = 1; i <= Math.Max(targetRow.RowIndex, 1); i++)
            {
                rows.Add(i == targetRow.RowIndex ? targetRow : EmptyRow(i, columnCount));
            }

            // 需要写描述时，目标图片行下方必须存在一条可识别的描述行。
            if (mode != BatchDescriptionMode.None && appendDescriptionRow)
            {
                rows.Add(EmptyRow(targetRow.RowIndex + 1, columnCount));
            }

            if (extraRows != null)
            {
                rows.AddRange(extraRows);
            }

            return new BatchInsertPlanningInput(
                options,
                Target(targetRow.RowIndex, startColumn),
                rows,
                groups,
                Shape(columnCount, imagesPerRow),
                tableUsesFixedColumnWidth: true);
        }

        // ------------------------------------------------------------ 普通模式矩阵

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Normal_plan_places_images_left_to_right_from_target_row(int imagesPerRow)
        {
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(imagesPerRow, fileCount: imagesPerRow * 2, columnCount: imagesPerRow));

            Assert.True(result.IsSuccess);
            var images = result.Plan.Images;

            Assert.Equal(imagesPerRow * 2, images.Count);
            for (int i = 0; i < imagesPerRow; i++)
            {
                Assert.Equal(2, images[i].RowIndex);
                Assert.Equal(i + 1, images[i].ColumnIndex);
            }

            for (int i = 0; i < imagesPerRow; i++)
            {
                Assert.Equal(3, images[imagesPerRow + i].RowIndex);
                Assert.Equal(i + 1, images[imagesPerRow + i].ColumnIndex);
            }
        }

        [Theory]
        [InlineData(1, 0)]
        [InlineData(1, 1)]
        [InlineData(2, 0)]
        [InlineData(2, 1)]
        [InlineData(2, 2)]
        [InlineData(3, 0)]
        [InlineData(3, 1)]
        [InlineData(3, 2)]
        [InlineData(3, 3)]
        [InlineData(4, 0)]
        [InlineData(4, 1)]
        [InlineData(4, 2)]
        [InlineData(4, 3)]
        [InlineData(4, 4)]
        public void Normal_plan_writes_na_only_for_the_unused_tail_of_the_last_group_row(
            int imagesPerRow, int remainder)
        {
            int fileCount = imagesPerRow + remainder;
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(imagesPerRow, fileCount, columnCount: imagesPerRow));

            Assert.True(result.IsSuccess);
            var na = result.Plan.NaWrites;

            if (imagesPerRow == 1)
            {
                Assert.Empty(na);
                return;
            }

            if (remainder == 0)
            {
                // 末行是整行，没有未使用尾部格。
                Assert.Empty(na);
                return;
            }

            int expectedCount = imagesPerRow - remainder;
            int lastImageRow = 2 + ((fileCount + imagesPerRow - 1) / imagesPerRow) - 1;
            Assert.Equal(expectedCount, na.Count);
            for (int i = 0; i < expectedCount; i++)
            {
                Assert.Equal(lastImageRow, na[i].RowIndex);
                Assert.Equal(remainder + 1 + i, na[i].ColumnIndex);
                Assert.Equal("N/A", na[i].Value);
                Assert.Equal(PlannedCellWriteKind.NaPlaceholder, na[i].Kind);
            }
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Normal_plan_adds_one_description_row_per_image_row(int imagesPerRow)
        {
            int fileCount = imagesPerRow * 2;
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(imagesPerRow, fileCount, imagesPerRow, BatchDescriptionMode.Manual));

            Assert.True(result.IsSuccess);
            Assert.Equal(fileCount, result.Plan.Descriptions.Count);
            Assert.Equal(2, result.Plan.Descriptions.Select(x => x.RowIndex).Distinct().Count());
            Assert.Equal(
                new[] { 3, 5 },
                result.Plan.Descriptions.Select(x => x.RowIndex).Distinct().OrderBy(x => x).ToArray());
        }

        [Fact]
        public void Normal_plan_filename_descriptions_follow_the_image_column()
        {
            var input = NormalInput(4, 3, 4, BatchDescriptionMode.FileName);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(3, result.Plan.Descriptions.Count);
            Assert.Equal(new[] { 1, 2, 3 }, result.Plan.Descriptions.Select(x => x.ColumnIndex).ToArray());
            Assert.All(result.Plan.Descriptions, x => Assert.Equal(3, x.RowIndex));
            Assert.Equal(new[] { "01", "02", "03" }, result.Plan.Descriptions.Select(x => x.Value).ToArray());
        }

        [Fact]
        public void Normal_plan_strips_filename_number_prefix_when_requested()
        {
            var files = new List<string> { @"C:\images\112 3M tape test.jpg" };
            var groups = new List<BatchInsertPlanningGroup>
            {
                new BatchInsertPlanningGroup("root", files, false),
            };
            var options = BatchInsertOptions.Create(
                2, false, 30f, BatchDescriptionMode.FileName, removeFilenameNumberPrefix: true);
            var input = new BatchInsertPlanningInput(
                options, Target(2, 1), new List<TableRowSnapshot> { EmptyRow(2, 2) }, groups, Shape(2, 2), true);

            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Single(result.Plan.Descriptions);
            Assert.Equal("3M tape test", result.Plan.Descriptions[0].Value);
        }

        [Fact]
        public void Normal_plan_numbering_targets_the_description_row_columns()
        {
            var files = new List<string> { @"C:\images\01.jpg", @"C:\images\02.jpg", @"C:\images\03.jpg" };
            var groups = new List<BatchInsertPlanningGroup>
            {
                new BatchInsertPlanningGroup("root", files, false),
            };
            var options = BatchInsertOptions.Create(
                3, false, 30f, BatchDescriptionMode.FileName, needAutoNumbering: true);
            var input = new BatchInsertPlanningInput(
                options, Target(2, 1), new List<TableRowSnapshot> { EmptyRow(2, 3) }, groups, Shape(3, 3), true);

            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(3, result.Plan.Numberings.Count);
            Assert.Equal(new[] { 1, 2, 3 }, result.Plan.Numberings.Select(x => x.ColumnIndex).ToArray());
            Assert.All(result.Plan.Numberings, x => Assert.Equal(3, x.RowIndex));
            Assert.All(result.Plan.Numberings, x => Assert.Equal(PlannedCellWriteKind.Numbering, x.Kind));
        }

        [Fact]
        public void Normal_plan_without_numbering_produces_no_numbering_writes()
        {
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(2, 4, 2, BatchDescriptionMode.FileName));

            Assert.True(result.IsSuccess);
            Assert.Empty(result.Plan.Numberings);
        }

        [Fact]
        public void Normal_plan_title_row_shifts_image_rows_down_by_one()
        {
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(2, 2, 2, BatchDescriptionMode.None, createTitleRow: true));

            Assert.True(result.IsSuccess);
            Assert.Contains(
                result.Plan.TableMutations,
                x => x.Kind == PlannedTableMutationKind.CreateTitleRow && x.RowIndex == 2);
            Assert.All(result.Plan.Images, x => Assert.Equal(3, x.RowIndex));
        }

        [Fact]
        public void Normal_plan_requests_preallocation_only_in_folder_mode()
        {
            var normal = BatchInsertPlanner.CreatePlan(NormalInput(2, 4, 2));
            Assert.True(normal.IsSuccess);
            Assert.False(normal.Plan.HasMutation(PlannedTableMutationKind.PreAllocateRows));

            var folderInput = NormalInput(2, 4, 2);
            var folder = BatchInsertPlanner.CreatePlan(new BatchInsertPlanningInput(
                folderInput.Options,
                folderInput.Target,
                folderInput.Rows,
                folderInput.Groups,
                folderInput.ColumnShapeStatus,
                folderInput.TableUsesFixedColumnWidth,
                isFolderMode: true));

            Assert.True(folder.IsSuccess);
            Assert.True(folder.Plan.HasMutation(PlannedTableMutationKind.PreAllocateRows));
        }

        // ------------------------------------------------------------ 列数策略（Task 6.1：只读判定、严格匹配）

        [Fact]
        public void Fewer_columns_are_rejected()
        {
            var result = BatchInsertPlanner.CreatePlan(NormalInput(4, 4, columnCount: 2));

            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.RejectionCode);
            Assert.Null(result.Plan);
        }

        [Fact]
        public void Fewer_columns_produce_no_column_mutation_of_any_kind()
        {
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(4, 4, columnCount: 2));

            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.RejectionCode);
            Assert.Null(result.Plan);
        }

        [Fact]
        public void More_columns_than_requested_is_rejected_not_deleted()
        {
            var result = BatchInsertPlanner.CreatePlan(
                NormalInput(2, 4, columnCount: 4));

            Assert.False(result.IsSuccess);
            // 2026-09-16 之后「多于请求」与「少于请求」是同一种拒绝：
            // 程序不删列，也不加列，只读判定。
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.RejectionCode);
            Assert.Null(result.Plan);
        }

        [Fact]
        public void Fixed_column_width_mutation_is_only_planned_when_needed()
        {
            var needsFix = BatchInsertPlanner.CreatePlan(NormalInput(2, 2, 2, fixedColumnWidth: false));
            Assert.True(needsFix.IsSuccess);
            Assert.True(needsFix.Plan.HasMutation(PlannedTableMutationKind.FixColumnWidth));

            var alreadyFixed = BatchInsertPlanner.CreatePlan(NormalInput(2, 2, 2, fixedColumnWidth: true));
            Assert.True(alreadyFixed.IsSuccess);
            Assert.False(alreadyFixed.Plan.HasMutation(PlannedTableMutationKind.FixColumnWidth));
        }

        [Fact]
        public void Column_shape_not_the_padded_row_snapshot_drives_the_policy()
        {
            // 真实 COM 来源按「每行图片数」截取行快照，表格缺列时该列会以 Unreadable 占位补齐，
            // 因此快照宽度恒等于 ImagesPerRow。列形判定只能相信写前捕获的可信普通行，
            // 否则 2 列表 + ImagesPerRow=4 会被行快照的 4 个「格」误判成「列数已匹配」。
            var files = new List<string>
            {
                @"C:\images\01.jpg", @"C:\images\02.jpg", @"C:\images\03.jpg", @"C:\images\04.jpg",
            };
            var groups = new List<BatchInsertPlanningGroup>
            {
                new BatchInsertPlanningGroup("root", files, false),
            };
            var options = BatchInsertOptions.Create(4, false, 30f, BatchDescriptionMode.None);
            var paddedRow = Row(
                2,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Unreadable,
                TableCellContentKind.Unreadable);

            var input = new BatchInsertPlanningInput(
                options,
                Target(2, 1),
                new List<TableRowSnapshot> { paddedRow },
                groups,
                TableColumnShapeStatus.Mismatch,
                tableUsesFixedColumnWidth: true);

            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.RejectionCode);
        }

        [Fact]
        public void Unknown_column_shape_is_rejected_instead_of_guessed()
        {
            var result = BatchInsertPlanner.CreatePlan(NormalInput(2, 2, columnCount: 0));

            Assert.False(result.IsSuccess);
            // 读不出列形必须是「无法判定」这一档，而不是含糊的「不一致」：
            // 两者的用户提示和下一步动作完全不同。
            Assert.Equal("COLUMN_SHAPE_UNDETERMINED", result.RejectionCode);
        }

        /// <summary>
        /// Task 5.2 / Phase 6.1：纯计划器在任何输入组合下都不得再产出「加列」。
        /// 该枚举值本身已在 Task 6.1 删除，这条用例改为锁定可观察结果：
        /// 列形不是 ExactMatch 时既没有计划，也不会有任何结构动作。
        /// </summary>
        [Fact]
        public void CreatePlan_NeverProducesAddColumns()
        {
            var inputs = new[]
            {
                NormalInput(4, 4, columnCount: 2),
                NormalInput(3, 3, columnCount: 1),
                NormalInput(2, 2, columnCount: 1),
                NormalInput(4, 4, columnCount: 0),
                NormalInput(2, 4, columnCount: 4),
            };

            foreach (var input in inputs)
            {
                var result = BatchInsertPlanner.CreatePlan(input);

                Assert.False(result.IsSuccess, "列形不是精确匹配时必须拒绝");
                Assert.Null(result.Plan);
            }
        }

        /// <summary>
        /// 计划里出现过的结构动作类别只有这几种；一旦有人重新引入「加列」，
        /// 这条断言会连同上面的拒绝契约一起失败。
        /// </summary>
        [Fact]
        public void Plan_mutations_are_limited_to_non_column_structure_actions()
        {
            var result = BatchInsertPlanner.CreatePlan(NormalInput(2, 4, 2));

            Assert.True(result.IsSuccess);
            Assert.All(
                result.Plan.TableMutations,
                mutation => Assert.True(
                    mutation.Kind == PlannedTableMutationKind.FixColumnWidth
                    || mutation.Kind == PlannedTableMutationKind.ClearNumbering
                    || mutation.Kind == PlannedTableMutationKind.PreAllocateRows
                    || mutation.Kind == PlannedTableMutationKind.CreateTitleRow,
                    "计划中出现了非预期的结构动作：" + mutation.Kind));
        }

        // ------------------------------------------------------------ 无有效文件

        [Fact]
        public void No_valid_files_produces_no_writes_at_all()
        {
            var result = BatchInsertPlanner.CreatePlan(NormalInput(2, 0, 2));

            Assert.False(result.IsSuccess);
            Assert.Equal("NO_VALID_FILES", result.RejectionCode);
            Assert.Null(result.Plan);
        }

        // ------------------------------------------------------------ 接续模式

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Continuation_plan_starts_at_the_selected_column_and_never_writes_na(int startColumn)
        {
            const int imagesPerRow = 4;
            const int targetRowIndex = 4;
            var targetRow = ImageRowWithGap(targetRowIndex, imagesPerRow, startColumn);

            var input = ContinuationInput(imagesPerRow, startColumn, fileCount: 1, columnCount: 4, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Empty(result.Plan.NaWrites);
            Assert.DoesNotContain(
                result.Plan.Images,
                x => x.RowIndex == targetRowIndex && x.ColumnIndex < startColumn);
            Assert.Single(result.Plan.Images);
            Assert.Equal(startColumn, result.Plan.Images[0].ColumnIndex);
            Assert.Equal(targetRowIndex, result.Plan.Images[0].RowIndex);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Continuation_plan_inserts_new_rows_before_the_same_downstream_row(int startColumn)
        {
            const int imagesPerRow = 4;
            const int targetRowIndex = 4;
            int originalDownstreamRow = targetRowIndex + 1;

            var targetRow = ImageRowWithGap(targetRowIndex, imagesPerRow, startColumn);

            // 剩余图片必须放不下首行，才会产生中间插行。
            var input = ContinuationInput(imagesPerRow, startColumn, fileCount: 9, columnCount: 4, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.NotEmpty(result.Plan.RowInsertions);
            Assert.All(
                result.Plan.RowInsertions,
                x => Assert.Equal(originalDownstreamRow, x.BeforeRowIndex));
            Assert.Equal(2, result.Plan.InsertedImageRowCount);
        }

        [Fact]
        public void Continuation_plan_fills_the_remaining_capacity_of_the_first_row_before_inserting()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);

            var input = ContinuationInput(4, 2, fileCount: 3, columnCount: 4, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(3, result.Plan.Images.Count);
            Assert.All(result.Plan.Images, x => Assert.Equal(4, x.RowIndex));
            Assert.Equal(new[] { 2, 3, 4 }, result.Plan.Images.Select(x => x.ColumnIndex).ToArray());
            Assert.Empty(result.Plan.RowInsertions);
        }

        [Fact]
        public void Continuation_plan_uses_one_row_unit_when_descriptions_are_disabled()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);

            var input = ContinuationInput(4, 2, fileCount: 7, columnCount: 4, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(1, result.Plan.InsertedImageRowCount);
            Assert.Equal(0, result.Plan.InsertedDescriptionRowCount);
            Assert.All(result.Plan.RowInsertions, x => Assert.Equal(PlannedRowKind.ImageRow, x.Kind));
        }

        [Fact]
        public void Continuation_plan_uses_two_row_units_when_descriptions_are_enabled()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);

            var input = ContinuationInput(
                4, 2, fileCount: 7, columnCount: 4, targetRow: targetRow, mode: BatchDescriptionMode.FileName);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(1, result.Plan.InsertedImageRowCount);
            Assert.Equal(1, result.Plan.InsertedDescriptionRowCount);
            // 接续块 = 图片行(4) + 描述行(5)，新行插在 6 之前。
            Assert.Contains(result.Plan.RowInsertions, x => x.Kind == PlannedRowKind.ImageRow && x.BeforeRowIndex == 6);
            Assert.Contains(result.Plan.RowInsertions, x => x.Kind == PlannedRowKind.DescriptionRow && x.BeforeRowIndex == 6);
        }

        [Fact]
        public void Continuation_writes_filename_descriptions_for_new_columns_only()
        {
            // 起始列为第 2 列，首行容量 1：第 1 个描述写到既有描述行的第 2 列，
            // 其余描述写到新插入的描述行；起始列左侧（第 1 列）绝不写入。
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty);

            var input = ContinuationInput(
                2, 2, fileCount: 3, columnCount: 2, targetRow: targetRow, mode: BatchDescriptionMode.FileName);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(3, result.Plan.Descriptions.Count);

            // 第一条描述落在既有描述行 (targetRow+1) 的第 2 列
            var first = result.Plan.Descriptions[0];
            Assert.Equal(5, first.RowIndex);
            Assert.Equal(2, first.ColumnIndex);
            Assert.Equal("01", first.Value);

            // 其余描述落在新插入的描述行 (beforeRow = 4 + 2 = 6，描述行在 7)，占满 1..N 列
            Assert.Equal(7, result.Plan.Descriptions[1].RowIndex);
            Assert.Equal(1, result.Plan.Descriptions[1].ColumnIndex);
            Assert.Equal("02", result.Plan.Descriptions[1].Value);
            Assert.Equal(7, result.Plan.Descriptions[2].RowIndex);
            Assert.Equal(2, result.Plan.Descriptions[2].ColumnIndex);
            Assert.Equal("03", result.Plan.Descriptions[2].Value);

            Assert.All(result.Plan.Descriptions, x => Assert.False(string.IsNullOrEmpty(x.Value)));
            // 起始列左侧的既有描述格不得被写入
            Assert.DoesNotContain(result.Plan.Descriptions, x => x.RowIndex == 5 && x.ColumnIndex < 2);
        }

        [Fact]
        public void Continuation_folder_name_descriptions_use_the_selected_group_title()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty);

            var input = ContinuationInput(
                2, 2, fileCount: 1, columnCount: 2, targetRow: targetRow, mode: BatchDescriptionMode.FolderName);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Single(result.Plan.Descriptions);
            Assert.Equal("selected", result.Plan.Descriptions[0].Value);
        }

        [Fact]
        public void Continuation_manual_description_produces_empty_values_not_missing_writes()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty);

            var input = ContinuationInput(
                2, 2, fileCount: 1, columnCount: 2, targetRow: targetRow, mode: BatchDescriptionMode.Manual);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Single(result.Plan.Descriptions);
            Assert.Equal(string.Empty, result.Plan.Descriptions[0].Value);
        }

        [Fact]
        public void Continuation_with_description_inserts_default_description_row_when_missing()
        {
            // Task 2.2 Step 1：缺少描述行不再拒绝整次接续，而是在图片行下方新建默认描述行。
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);

            var input = ContinuationInput(
                4,
                2,
                fileCount: 7,
                columnCount: 4,
                targetRow: targetRow,
                mode: BatchDescriptionMode.FileName,
                appendDescriptionRow: false);

            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Contains(
                result.Plan.RowInsertions,
                x => x.Kind == PlannedRowKind.DescriptionRow && x.BeforeRowIndex == targetRow.RowIndex + 1);
            Assert.DoesNotContain("TARGET_DESCRIPTION_ROW_MISSING", result.RejectionCode ?? string.Empty);
            // 目标图片行的 3 个描述写进新建描述行(5)，新增图片行(6)本身不产生描述写入。
            Assert.Equal(3, result.Plan.Descriptions.Count(x => x.RowIndex == targetRow.RowIndex + 1));
            Assert.DoesNotContain(result.Plan.Descriptions, x => x.RowIndex == targetRow.RowIndex + 2);
            Assert.DoesNotContain(
                result.Plan.Descriptions,
                x => x.RowIndex == targetRow.RowIndex + 1 && x.ColumnIndex < 2);
        }

        [Fact]
        public void Continuation_inserts_default_description_row_when_the_next_row_is_an_image_row()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);
            var nextRowIsImageRow = ImageRow(5, 4);

            var input = ContinuationInput(
                4,
                2,
                fileCount: 7,
                columnCount: 4,
                targetRow: targetRow,
                mode: BatchDescriptionMode.FileName,
                extraRows: new[] { nextRowIsImageRow },
                appendDescriptionRow: false);

            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Contains(
                result.Plan.RowInsertions,
                x => x.Kind == PlannedRowKind.DescriptionRow && x.BeforeRowIndex == 5);
            // 计划绝不把已有图片行当成描述行写入：描述只落在新建的描述行(5)上。
            Assert.Equal(3, result.Plan.Descriptions.Count(x => x.RowIndex == 5));
            Assert.DoesNotContain(result.Plan.Descriptions, x => x.RowIndex == 6);
        }

        [Fact]
        public void Continuation_inserts_default_row_when_the_next_row_holds_downstream_text()
        {
            // 回归（Task 2.2 Step 2）：图片行下一行仅第 1 列有普通下游文字，
            // 且第 1 列图片行没有图片时必须新建默认描述行，原文字整体下移且保持不变。
            var targetRow = Row(4, TableCellContentKind.Empty, TableCellContentKind.Empty);
            var downstreamTextRow = Row(5, TableCellContentKind.Text, TableCellContentKind.Empty);

            var input = ContinuationInput(
                2,
                1,
                fileCount: 3,
                columnCount: 2,
                targetRow: targetRow,
                mode: BatchDescriptionMode.FileName,
                extraRows: new[] { downstreamTextRow },
                appendDescriptionRow: false);

            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Contains(
                result.Plan.RowInsertions,
                x => x.Kind == PlannedRowKind.DescriptionRow && x.BeforeRowIndex == 5);
            // 目标行描述写进新描述行(5)，新增图片行整体下移到 6、其描述行到 7。
            Assert.All(result.Plan.Descriptions.Where(x => x.RowIndex == 5), x => Assert.True(x.ColumnIndex <= 2));
            Assert.Equal(3, result.Plan.Descriptions.Count);
            Assert.Equal(6, result.Plan.Images[2].RowIndex);
            Assert.Contains(result.Plan.Descriptions, x => x.RowIndex == 7);
        }

        [Fact]
        public void Continuation_plan_does_not_write_descriptions_left_of_the_start_column()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);

            var input = ContinuationInput(
                4, 2, fileCount: 3, columnCount: 4, targetRow: targetRow, mode: BatchDescriptionMode.FileName);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.All(result.Plan.Descriptions, x => Assert.True(x.ColumnIndex >= 2));
            Assert.All(result.Plan.Numberings, x => Assert.True(x.ColumnIndex >= 2));
        }

        [Fact]
        public void Continuation_plan_never_plans_fixed_column_width_or_description_row_insertion_without_descriptions()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty,
                TableCellContentKind.Empty);

            var input = ContinuationInput(4, 2, fileCount: 7, columnCount: 4, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.False(result.Plan.HasMutation(PlannedTableMutationKind.FixColumnWidth));
            Assert.False(result.Plan.HasMutation(PlannedTableMutationKind.CreateTitleRow));
        }

        [Fact]
        public void Continuation_accepts_a_pure_na_placeholder_start_cell()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.PureNaPlaceholder,
                TableCellContentKind.PureNaPlaceholder,
                TableCellContentKind.Empty);

            var input = ContinuationInput(4, 2, fileCount: 2, columnCount: 4, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.True(result.IsSuccess);
            Assert.Equal(2, result.Plan.Images.Count);
            Assert.Equal(new[] { 2, 3 }, result.Plan.Images.Select(x => x.ColumnIndex).ToArray());
        }

        // ------------------------------------------------------------ 接续拒绝矩阵

        [Theory]
        [InlineData((int)TableCellContentKind.InlineImage, "TARGET_HAS_IMAGE")]
        [InlineData((int)TableCellContentKind.FloatingImage, "TARGET_HAS_IMAGE")]
        [InlineData((int)TableCellContentKind.Text, "TARGET_TEXT_NOT_PLACEHOLDER")]
        [InlineData((int)TableCellContentKind.Field, "TARGET_FIELD_NOT_PLACEHOLDER")]
        [InlineData((int)TableCellContentKind.Bookmark, "TARGET_PROTECTED_OBJECT")]
        [InlineData((int)TableCellContentKind.ContentControl, "TARGET_PROTECTED_OBJECT")]
        [InlineData((int)TableCellContentKind.Comment, "TARGET_PROTECTED_OBJECT")]
        [InlineData((int)TableCellContentKind.Revision, "TARGET_PROTECTED_OBJECT")]
        [InlineData((int)TableCellContentKind.NestedTable, "TARGET_PROTECTED_OBJECT")]
        [InlineData((int)TableCellContentKind.Merged, "TARGET_MERGED")]
        [InlineData((int)TableCellContentKind.Unreadable, "TARGET_UNREADABLE")]
        public void Continuation_rejects_invalid_start_cells_with_specific_codes(int kindValue, string expectedCode)
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                (TableCellContentKind)kindValue);

            var input = ContinuationInput(2, 2, fileCount: 2, columnCount: 2, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.Equal(expectedCode, result.RejectionCode);
            Assert.Null(result.Plan);
        }

        [Fact]
        public void Continuation_rejects_a_lowercase_na_start_cell_as_user_text()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Text);

            var input = ContinuationInput(2, 2, fileCount: 1, columnCount: 2, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.Equal("TARGET_TEXT_NOT_PLACEHOLDER", result.RejectionCode);
        }

        [Fact]
        public void Continuation_rejects_starting_at_first_column_of_a_row_that_is_not_fully_empty()
        {
            var targetRow = Row(4,
                TableCellContentKind.Empty,
                TableCellContentKind.InlineImage);

            var input = ContinuationInput(2, 1, fileCount: 2, columnCount: 2, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.Equal("TARGET_ROW_UNRECOGNIZED", result.RejectionCode);
        }

        [Fact]
        public void Continuation_rejects_a_description_row_as_start()
        {
            var targetRow = Row(4,
                TableCellContentKind.Text,
                TableCellContentKind.Text);

            var input = ContinuationInput(2, 1, fileCount: 1, columnCount: 2, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.False(string.IsNullOrEmpty(result.RejectionCode));
        }

        [Fact]
        public void Continuation_rejects_a_start_column_beyond_images_per_row()
        {
            var targetRow = Row(4,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Empty);

            var input = ContinuationInput(2, 3, fileCount: 1, columnCount: 2, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.Equal("TARGET_COLUMN_OUT_OF_RANGE", result.RejectionCode);
        }

        [Fact]
        public void Continuation_rejects_fewer_columns_even_when_gate_validated()
        {
            var targetRow = Row(4, TableCellContentKind.InlineImage, TableCellContentKind.InlineImage);

            var input = ContinuationInput(4, 2, fileCount: 1, columnCount: 2, targetRow: targetRow);
            var result = BatchInsertPlanner.CreatePlan(input);

            Assert.False(result.IsSuccess);
            Assert.Equal("COLUMN_COUNT_MISMATCH", result.RejectionCode);
        }

        [Fact]
        public void Every_rejection_code_maps_to_a_non_empty_user_message()
        {
            foreach (BatchInsertRejectionCode code in System.Enum.GetValues(typeof(BatchInsertRejectionCode)))
            {
                if (code == BatchInsertRejectionCode.None)
                {
                    continue;
                }

                Assert.False(string.IsNullOrWhiteSpace(BatchInsertPlanResult.Describe(code)));
                var rejected = BatchInsertPlanResult.Reject(code);
                Assert.False(rejected.IsSuccess);
                Assert.Null(rejected.Plan);
                Assert.Equal(code.ToCode(), rejected.RejectionCode);
                Assert.False(string.IsNullOrEmpty(rejected.RejectionCode));
            }
        }
    }
}
