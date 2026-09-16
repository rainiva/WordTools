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
        public void Prepare_without_valid_files_produces_no_plan()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 2, Path.Combine(_tempDirectory, "missing.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false),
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
                new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: true),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("列", error);
            // 快照必须在判定之前发生；端口没有写方法，因此不可能出现任何写入。
            Assert.Equal(1, source.ReadCount);
        }

        [Fact]
        public void Prepare_two_to_four_emits_add_columns_without_writing()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 4, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: true),
                out prepared,
                out error);

            Assert.True(success, error);
            Assert.NotNull(prepared);
            Assert.True(prepared.Plan.RequiresColumnExpansion);
            Assert.Contains(
                prepared.Plan.TableMutations,
                mutation => mutation.Kind == PlannedTableMutationKind.AddColumns);
            Assert.Equal(2, prepared.OriginalColumnCount);
            Assert.Equal(BatchInsertColumnAction.Expand, prepared.ColumnAction);
            Assert.Equal(1, source.ReadCount);
        }

        [Fact]
        public void Prepare_two_to_four_without_capability_returns_column_count_mismatch()
        {
            var source = new RecordingPreparationSource(columns: 2);
            var service = new BatchInsertPlanPreparationService(source);

            BatchInsertPreparedRun prepared;
            string error;
            var success = service.TryPrepare(
                Request(imagesPerRow: 4, CreateTempImage("a.jpg")),
                Identity(),
                new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false),
                out prepared,
                out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("列", error);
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
                new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false),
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
                new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false),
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
                executionPolicy: new BatchInsertExecutionPolicy(false),
                prepared: out prepared,
                error: out error);

            Assert.False(success);
            Assert.Null(prepared);
            Assert.Contains("目标表格不可用", error);
        }

        private BatchInsertRequest Request(int imagesPerRow, params string[] files)
        {
            var options = BatchInsertOptions.Create(
                imagesPerRow,
                continueFromCursor: false,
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

                snapshot = new BatchInsertPreparationSnapshot(
                    new List<TableRowSnapshot> { new TableRowSnapshot(1, cells) },
                    _columns,
                    tableUsesFixedColumnWidth: true);
                return true;
            }
        }
    }
}
