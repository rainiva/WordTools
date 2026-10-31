using System;
using System.Collections.Generic;
using System.IO;
using WordTools.Services;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 发布阻断修复计划 Task 1.1 Step 2：准备顺序与失败语义。
    ///
    /// 这些测试不启动 Word：表格读取通过只读端口注入，端口本身没有写方法，
    /// 因此「准备阶段不写文档」是类型层面的保证，而不是靠用例声明。
    /// </summary>
    public sealed class BatchInsertPlanPreparationServiceTests : IDisposable
    {
        private readonly string _tempDirectory;

        public BatchInsertPlanPreparationServiceTests()
        {
            _tempDirectory = Path.Combine(
                Path.GetTempPath(),
                "wordtools-prep-test-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tempDirectory);
        }

        public void Dispose()
        {
            try
            {
                if (Directory.Exists(_tempDirectory))
                {
                    Directory.Delete(_tempDirectory, recursive: true);
                }
            }
            catch
            {
                // 临时目录清理失败不影响测试结论。
            }
        }

        [Fact]
        public void Prepare_preserves_raw_folder_name_for_relative_title_descriptions()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var request = new BatchInsertRequest(BatchInsertSourceMode.Folder, _tempDirectory,
                new[] { new BatchInsertGroup
                {
                    Title = @"workshop\73-XP770-2", FolderName = "73-XP770-2",
                    Files = new[] { CreateTempImage("a.jpg") }, CreateTitleRow = true
                } }, BatchInsertOptions.Create(2, false, 30f, BatchDescriptionMode.FolderName));
            var service = new BatchInsertPlanPreparationService(source);
            Assert.True(service.TryPrepare(request, Identity(), new BatchInsertExecutionPolicy(),
                out var prepared, out var error), error);
            Assert.Equal("XP770-2", Assert.Single(prepared.Plan.Descriptions).Value);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        public void Prepared_title_actions_keep_the_filtered_group_identity(int invalidGroup)
        {
            var groups = new List<BatchInsertGroup>();
            for (int index = 0; index < 3; index++)
            {
                groups.Add(new BatchInsertGroup
                {
                    Title = "title-" + index,
                    FolderName = "folder-" + index,
                    Files = new[] { index == invalidGroup
                        ? Path.Combine(_tempDirectory, "missing.jpg")
                        : CreateTempImage(index + ".jpg") },
                    CreateTitleRow = true
                });
            }
            var request = new BatchInsertRequest(BatchInsertSourceMode.Folder, _tempDirectory,
                groups, BatchInsertOptions.Create(2, false, 30f, BatchDescriptionMode.FolderName));
            var service = new BatchInsertPlanPreparationService(new RecordingPreparationSource(2));
            Assert.True(service.TryPrepare(request, Identity(), new BatchInsertExecutionPolicy(),
                out var prepared, out var error), error);
            var titles = System.Linq.Enumerable.ToArray(System.Linq.Enumerable.Where(
                prepared.Plan.TableMutations, x => x.Kind == PlannedTableMutationKind.CreateTitleRow));
            Assert.Equal(2, titles.Length);
            int action = 0;
            for (int index = 0; index < groups.Count; index++)
            {
                if (index == invalidGroup) continue;
                Assert.Equal(groups[index].Title, titles[action++].Title);
            }
            // The immutable plan must not consult a later mutation of the original request.
            groups[0].Title = "changed-after-planning";
            Assert.DoesNotContain(titles, x => x.Title == "changed-after-planning");
        }

        [Fact]
        public void Prepare_without_valid_files_produces_no_plan()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, Path.Combine(_tempDirectory, "missing.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("没有可用的图片文件", error);
            // 没有有效文件时不得触碰 Word。
            Assert.Equal(0, source.ReadCount);
        }

        [Fact]
        public void Prepare_four_to_two_is_rejected_after_snapshot_without_any_action()
        {
            var source = new RecordingPreparationSource(columns: 4);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("列", error);
            // 快照必须在判定之前发生；端口没有写方法，因此不可能出现任何写入。
            Assert.Equal(1, source.ReadCount);
        }

        /// <summary>
        /// 列数不足不再是「可以自动修复的差异」：准备服务必须拒绝，
        /// 且拒绝发生在 Planner 之前（因此不会产出任何带结构动作的计划）。
        /// </summary>
        [Fact]
        public void Prepare_two_to_four_is_rejected_as_a_mismatch_before_any_action()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            BatchInsertColumnAction columnAction;
            var success = service.TryPrepare(
                Request(imagesPerRow: 4, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error,
                out columnAction);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Equal(BatchInsertColumnAction.RejectMismatch, columnAction);
            // 提示必须带上真实列数与设置值，用户才知道该改哪一边。
            Assert.Contains("当前图片行有 2 列", error);
            Assert.Contains("每行图片数", error);
            Assert.Contains("文档未被修改", error);
            Assert.Equal(1, source.ReadCount);
        }

        [Fact]
        public void Prepare_does_not_call_the_planner_when_the_target_snapshot_fails()
        {
            var source = new RecordingPreparationSource(columns: 2) { FailRead = true };
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("无法读取目标行状态", error);
            Assert.Equal(1, source.ReadCount);
        }

        [Fact]
        public void Prepare_records_invalid_files_but_continues_with_valid_ones()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);
            var good = CreateTempImage("good.jpg");
            var bad = Path.Combine(_tempDirectory, "bad.jpg"); // 不存在

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, good, bad),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error);

            Assert.True(success, error);
            Assert.Single(prepared.InvalidFiles);
            Assert.Equal(1, prepared.ValidFileCount);
            Assert.Single(prepared.Plan.Images);
        }

        [Fact]
        public void Prepare_rejects_missing_target()
        {
            var service = new BatchInsertPlanPreparationService(new RecordingPreparationSource(columns: 2));

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, CreateTempImage("a.jpg")),
                target: null,
                executionPolicy: new BatchInsertExecutionPolicy(),
                prepared: out prepared,
                error: out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("目标表格不可用", error);
        }

        // ---------------------------------------------------------------- Task 5.2 / 6.2：严格列校验

        /// <summary>
        /// 普通模式下列数不足（2 列表请求 4 张/行）必须在写入前拒绝。
        /// 目标语义：列数与「每行图片数」不一致即拒绝，程序不替用户改表。
        /// </summary>
        [Fact]
        public void Prepare_NormalMismatch_RejectsBeforeAnyAction()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 4, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("列", error);
            // 只读一次快照；端口没有写方法，因此「写前拒绝」是类型层面的保证。
            Assert.Equal(1, source.ReadCount);
        }

        /// <summary>
        /// 接续模式同样必须严格校验：否则用户只要切换模式就能绕过新边界。
        /// </summary>
        [Fact]
        public void Prepare_ContinuationMismatch_RejectsBeforeAnyAction()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 4, continueFromCursor: true, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("列", error);
            Assert.Equal(1, source.ReadCount);
        }

        /// <summary>
        /// 无法可靠判定列形时必须拒绝，并且给「无法安全确认」这一条专用提示。
        ///
        /// 如果落回通用的「列数与设置不一致」提示，用户会去改「每行图片数」，
        /// 而真正该做的是把光标放到普通、未合并的图片行。
        /// </summary>
        [Fact]
        public void Prepare_UndeterminedColumnShape_RejectsBeforeAnyAction()
        {
            // columns: 0 表示列形不可读（注入 Undetermined 快照）。
            var source = new RecordingPreparationSource(columns: 0);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            BatchInsertColumnAction columnAction;
            var success = service.TryPrepare(
                Request(imagesPerRow: 4, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error,
                out columnAction);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Equal(BatchInsertColumnAction.RejectUndetermined, columnAction);
            Assert.Equal(1, source.ReadCount);
            Assert.Contains("无法安全确认", error);
            Assert.Contains("没有插入图片", error);
            Assert.Contains("普通、未合并的图片行", error);
        }

        /// <summary>
        /// 真实源的新契约（单格拓扑修复）：读取成功但列形 Undetermined 时
        /// TryRead=true 且快照保留 Undetermined 结论，准备服务必须统一判成
        /// RejectUndetermined 并在 Planner 之前终止。
        /// </summary>
        [Fact]
        public void Prepare_AmbiguousSingleCellTopology_RejectsUndeterminedBeforePlanning()
        {
            var source = new RecordingPreparationSource(columns: 0)
            {
                UndeterminedReason = TableColumnShapePolicy.ReasonSingleCellTopologyAmbiguous,
            };
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            BatchInsertColumnAction columnAction;
            var success = service.TryPrepare(
                Request(imagesPerRow: 1, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error,
                out columnAction);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Equal(BatchInsertColumnAction.RejectUndetermined, columnAction);
            Assert.Equal(1, source.ReadCount);
            Assert.Contains("无法安全确认", error);
            Assert.Contains("没有插入图片", error);
        }

        /// <summary>
        /// 读取失败与「读取成功但不可判定」都必须审计为 RejectUndetermined：
        /// Keep 绝不允许成为失败读取的默认审计结论，否则收据会把拒绝伪装成精确匹配。
        /// </summary>
        [Fact]
        public void Prepare_failed_read_is_audited_as_reject_undetermined_never_keep()
        {
            var source = new RecordingPreparationSource(columns: 2) { FailRead = true };
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            BatchInsertColumnAction columnAction;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(),
                out prepared,
                out error,
                out columnAction);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Equal(BatchInsertColumnAction.RejectUndetermined, columnAction);
            Assert.Equal(1, source.ReadCount);
        }

        private BatchInsertRequest Request(int imagesPerRow, params string[] files)
        {
            return Request(imagesPerRow, continueFromCursor: false, files);
        }

        private BatchInsertRequest Request(int imagesPerRow, bool continueFromCursor, params string[] files)
        {
            var options = BatchInsertOptions.Create(
                imagesPerRow,
                continueFromCursor: continueFromCursor,
                minHeight: 30f,
                descriptionMode: BatchDescriptionMode.None,
                removeFilenameNumberPrefix: false,
                needAutoNumbering: false,
                useNativeNumbering: false);

            return new BatchInsertRequest(
                BatchInsertSourceMode.SelectedFiles,
                _tempDirectory,
                new[]
                {
                    new BatchInsertGroup
                    {
                        Title = string.Empty,
                        Files = files,
                        CreateTitleRow = false,
                    },
                },
                options);
        }

        private static BatchInsertTargetIdentity Identity()
        {
            return new BatchInsertTargetIdentity(
                documentKey: "unit-test.docx",
                tableStart: 0,
                tableEnd: 100,
                rowIndex: 1,
                columnIndex: 1,
                cellStart: 1);
        }

        private string CreateTempImage(string name)
        {
            var path = Path.Combine(_tempDirectory, name);
            File.WriteAllBytes(path, new byte[] { 1, 2, 3, 4 });
            return path;
        }

        /// <summary>只读端口的测试替身：记录读取次数，可注入失败。</summary>
        private sealed class RecordingPreparationSource : IBatchInsertPlanPreparationSource
        {
            private readonly int _columns;

            internal RecordingPreparationSource(int columns)
            {
                _columns = columns;
            }

            internal int ReadCount { get; private set; }

            internal bool FailRead { get; set; }

            /// <summary>注入的 Undetermined 原因码；不设置时沿用 MERGED。</summary>
            internal string UndeterminedReason { get; set; }

            public bool TryRead(
                BatchInsertTargetIdentity target,
                BatchInsertOptions options,
                out BatchInsertPreparationSnapshot snapshot,
                out string error)
            {
                ReadCount++;
                snapshot = null;
                error = null;

                if (FailRead)
                {
                    error = "无法读取目标行状态，已停止且未做任何修改：注入失败";
                    return false;
                }

                var cells = new List<TableCellSnapshot>();
                for (var column = 1; column <= _columns; column++)
                {
                    cells.Add(new TableCellSnapshot(
                        rowIndex: 1,
                        columnIndex: column,
                        kind: TableCellContentKind.Empty,
                        normalizedText: string.Empty));
                }

                // columns <= 0 表示列形读不出来：必须落进 Undetermined，而不是被当成「0 列」。
                var columnShape = _columns < 1
                    ? TableColumnShapeSnapshot.Undetermined(UndeterminedReason ?? TableColumnShapePolicy.ReasonMerged)
                    : TableColumnShapePolicy.Classify(
                        new TableColumnShapeRowSignals(
                            _columns,
                            hasMergeSignal: false,
                            hasUnreadableSignal: false,
                            widthsReadable: true,
                            cellWidths: Widths(_columns),
                            tableGridColumnCount: _columns),
                        templateRowIndex: 1,
                        requestedColumns: options.ImagesPerRow);

                snapshot = new BatchInsertPreparationSnapshot(
                    new List<TableRowSnapshot> { new TableRowSnapshot(1, cells) },
                    columnShape,
                    tableUsesFixedColumnWidth: true);
                return true;
            }

            private static List<float> Widths(int count)
            {
                var widths = new List<float>(count);
                for (var i = 0; i < count; i++)
                {
                    widths.Add(100f + i);
                }

                return widths;
            }
        }
    }
}
