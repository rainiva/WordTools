using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;
using WordTools.Tests.Fixtures;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 唯一编号刷新计划执行契约（V2 计划 Task 7）。
    ///
    /// Task 6 锁定了 planner 的逐操作投影；本文件锁定「谁消费这份投影」的唯一语义：
    /// - UseCase 组装 Reader → Planner → Executor，全仓只有这一条派发路径；
    /// - Executor 按 scanStart 过滤写入类操作（光标前只计数不落笔），Clear 不受光标限制；
    /// - Failure 操作同样真实尝试写入，失败文案取自写入端（COM）而非 planner 理由；Skip 完全不记账；
    /// - 原生会话以首个实际写入的编号懒创建，并在本次执行内复用；
    /// - 取消在操作边界生效，剩余操作不执行；
    /// - ScreenUpdating 保存/恢复（01-com-office 规则）。
    ///
    /// COM 写入端通过 <see cref="INumberingCellWriter"/> 接缝注入假实现——这里锁定的是
    /// 派发与记账语义，不是 Word 行为本身（Word 行为由 automation 真 Word E2E 层负责）。
    /// </summary>
    public sealed class NumberingRefreshSinglePathContractTests
    {
        // ==================== Executor 契约 ====================

        [Fact]
        public void Executor_writes_only_operations_at_or_after_scan_start()
        {
            var operations = AllWrongTwoGroupPlan();
            var writer = new FakeCellWriter();

            var result = new NumberingOperationResult();
            var progress = new List<string>();
            CreateExecutor(writer).Execute(
                operations,
                scanStartRow: 4,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: message => progress.Add(message ?? string.Empty),
                result: result,
                isCancellationRequested: null);

            // 光标前（scanStart=4）的组 1 只计数不落笔；组 2 两格都写入。
            Assert.Equal(
                new[] { Op(4, 1, 3), Op(4, 2, 4) },
                writer.Writes.Select(write => WriteKey(write)).ToArray());
            Assert.Equal(2, result.Attempted);
            Assert.Equal(2, result.Succeeded);
            Assert.Empty(result.Failures);
            Assert.Contains(progress, message => message == "正在更新编号...");
        }

        [Fact]
        public void Executor_honors_clear_operations_before_scan_start()
        {
            // 孤立编号清理是 planner 语义的一部分，不允许被光标位置吞掉
            // （Task 6 分歧取证 AC-EQ-STRAY / AC-EQ-CURSOR-BASE：旧 regex 路径把孤立编号续排）。
            // scanStart 刻意取 3 并把 Clear 与一条 WriteText 同放在第 2 行：删掉执行端的
            // `!isClear` 豁免时，Clear 会随写入类操作一起被过滤，本用例必须转红。
            var operations = NumberingRefreshPlanner.CreatePlan(
                new List<NumberingRefreshRowSnapshot>
                {
                    NumberingRefreshCases.ImageRow(1, 1),
                    NumberingRefreshCases.DescriptionRow(2, "5. 01", "2. 02"),
                    NumberingRefreshCases.ImageRow(3, 1, 2),
                    NumberingRefreshCases.DescriptionRow(4, "7. 03", "8. 04"),
                },
                columnCount: 2).Operations;
            var writer = new FakeCellWriter();

            var result = new NumberingOperationResult();
            CreateExecutor(writer).Execute(
                operations,
                scanStartRow: 3,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: null,
                result: result,
                isCancellationRequested: null);

            // 第 2 行整体在光标前：补写（1 号位）被过滤，孤立编号仍清理；
            // 编号序列按 planner 投影连续，故第 4 行两格补写为 2、3。
            Assert.Equal(new[] { ClearKey(2, 2) }, writer.Clears);
            Assert.Equal(new[] { Op(4, 1, 2), Op(4, 2, 3) }, writer.Writes.Select(WriteKey).ToArray());
            Assert.Equal(3, result.Attempted);
            Assert.Equal(3, result.Succeeded);
        }

        [Fact]
        public void Executor_pumps_ui_every_fifty_writes()
        {
            // 消息泵是 01-com-office 的节流要求：每 50 格一次，不多不少（120 格 → 2 次）。
            var operations = Enumerable.Range(0, 120).Select(index => new NumberingRefreshOperation
            {
                Kind = NumberingOperationKind.WriteText,
                RowIndex = 2,
                ColumnIndex = 1,
                Number = index + 1,
            }).ToList();
            var writer = new FakeCellWriter();
            int pumps = 0;

            var result = new NumberingOperationResult();
            CreateExecutor(writer, pumpUi: () => pumps++).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: null,
                result: result,
                isCancellationRequested: null);

            Assert.Equal(120, writer.Writes.Count);
            Assert.Equal(2, pumps);
        }

        [Fact]
        public void Production_adapter_maps_each_alignment_code_to_its_own_enum()
        {
            // 入参 1/2/3 不是 WdParagraphAlignment 的底值：数值强转会产生错误对齐，
            // 因此生产映射 owner（WordNumberingExecutionAdapter）必须被逐个值钉住。
            var adapter = new WordNumberingExecutionAdapter();

            Assert.Equal(WdParagraphAlignment.wdAlignParagraphLeft, adapter.ToAlignment(1));
            Assert.Equal(WdParagraphAlignment.wdAlignParagraphCenter, adapter.ToAlignment(2));
            Assert.Equal(WdParagraphAlignment.wdAlignParagraphRight, adapter.ToAlignment(3));
            // 未知取值回落居中，且不得与左/右撞车。
            Assert.Equal(WdParagraphAlignment.wdAlignParagraphCenter, adapter.ToAlignment(0));
        }

        [Fact]
        public void Executor_failure_operation_attempts_write_and_records_com_error()
        {
            // 锁定 AC-EQ-MERGED 执行计数形状 (attempted=2, succeeded=1, failures=1)：
            // Failure 投影格真实尝试写入，失败文案来自写入端（COM）而不是 planner 理由。
            var operations = PlanOperations(NumberingRefreshCases.UnreadableDescriptionCell());
            var writer = new FakeCellWriter();
            writer.ThrowOnWrite = new List<int[]> { new[] { 2, 2 } };

            var result = new NumberingOperationResult();
            CreateExecutor(writer).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: null,
                result: result,
                isCancellationRequested: null);

            // (2,1) 当前值已正确 → Skip 不落笔；(2,2) Failure → 尝试写入并失败。
            Assert.Empty(writer.Writes);
            Assert.Equal(new[] { "第 2 行第 2 列：COM 拒绝访问" }, result.Failures);
            Assert.Equal(1, result.Attempted);
            Assert.Equal(0, result.Succeeded);
        }

        [Fact]
        public void Executor_skips_already_correct_cells_without_any_accounting()
        {
            var operations = PlanOperations(NumberingRefreshCases.AlreadyCorrectTextNumbers());
            var writer = new FakeCellWriter();

            var result = new NumberingOperationResult();
            var progress = new List<string>();
            CreateExecutor(writer).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: message => progress.Add(message ?? string.Empty),
                result: result,
                isCancellationRequested: null);

            Assert.Empty(writer.Writes);
            Assert.Empty(writer.Clears);
            Assert.True(result.IsNoOp);
            // 纯 Skip 计划必须完全静默（「编号已是最新」总结归 UseCase 发）。
            Assert.Empty(progress);
        }

        [Fact]
        public void Executor_creates_native_session_once_at_first_write_number()
        {
            var operations = PlanOperations(NumberingRefreshCases.NativeAndTextMixed());
            var writer = new FakeCellWriter();
            var createdNumbers = new List<int>();
            var sessions = new Dictionary<int, object>();

            var result = new NumberingOperationResult();
            CreateExecutor(writer, startNumber =>
            {
                createdNumbers.Add(startNumber);
                object session;
                if (!sessions.TryGetValue(startNumber, out session))
                {
                    session = new object();
                    sessions[startNumber] = session;
                }

                return session;
            }).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: true,
                progress: null,
                result: result,
                isCancellationRequested: null);

            Assert.Equal(new[] { 1 }, createdNumbers);
            Assert.Equal(2, writer.Writes.Count);
            Assert.All(writer.Writes, write => Assert.Same(sessions[1], write.Session));
            Assert.Equal(new[] { Op(2, 1, 1), Op(2, 2, 2) }, writer.Writes.Select(WriteKey).ToArray());
            Assert.Equal(2, result.Succeeded);
        }

        [Fact]
        public void Executor_native_session_creation_failure_is_recorded_without_writes()
        {
            var operations = PlanOperations(NumberingRefreshCases.NativeAndTextMixed());
            var writer = new FakeCellWriter();

            var result = new NumberingOperationResult();
            CreateExecutor(writer, startNumber =>
            {
                throw new InvalidOperationException("无法创建原生编号会话");
            }).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: true,
                progress: null,
                result: result,
                isCancellationRequested: null);

            Assert.Empty(writer.Writes);
            Assert.Equal(2, result.Attempted);
            Assert.Equal(0, result.Succeeded);
            Assert.All(result.Failures, failure => Assert.Contains("无法创建原生编号会话", failure));
        }

        [Fact]
        public void Executor_stops_at_cancellation_boundary()
        {
            var operations = PlanOperations(NumberingRefreshCases.ImageRowWithEmptyDescriptions());
            var writer = new FakeCellWriter();
            int writesObservedAtCancel = -1;
            var cancelAfterFirstWrite = new Func<bool>(() =>
                writer.Writes.Count >= 1
                    ? (writesObservedAtCancel = writesObservedAtCancel < 0 ? writer.Writes.Count : writesObservedAtCancel) > 0
                    : false);

            var result = new NumberingOperationResult();
            CreateExecutor(writer).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: null,
                result: result,
                isCancellationRequested: cancelAfterFirstWrite);

            Assert.Equal(new[] { Op(2, 1, 1) }, writer.Writes.Select(WriteKey).ToArray());
            Assert.Equal(1, result.Attempted);
            Assert.Equal(1, result.Succeeded);
        }

        [Fact]
        public void Executor_writer_exception_is_recorded_with_cell_coordinates()
        {
            var operations = PlanOperations(NumberingRefreshCases.ImageRowWithEmptyDescriptions());
            var writer = new FakeCellWriter();
            writer.ThrowOnWrite = new List<int[]> { new[] { 2, 2 } };

            var result = new NumberingOperationResult();
            CreateExecutor(writer).Execute(
                operations,
                scanStartRow: 1,
                wdAlignment: WdParagraphAlignment.wdAlignParagraphCenter,
                hasNativeNumbering: false,
                progress: null,
                result: result,
                isCancellationRequested: null);

            Assert.Equal(new[] { "第 2 行第 2 列：COM 拒绝访问" }, result.Failures);
            Assert.Equal(2, result.Attempted);
            Assert.Equal(1, result.Succeeded);
            Assert.True(result.IsPartial);
        }

        // ==================== UseCase 契约 ====================

        [Fact]
        public void UseCase_null_table_or_document_is_noop()
        {
            var result = new NumberingRefreshUseCase().Execute(null);
            Assert.NotNull(result);
            Assert.True(result.IsNoOp);

            result = new NumberingRefreshUseCase().Execute(new NumberingRefreshCommand());
            Assert.NotNull(result);
            Assert.True(result.IsNoOp);
        }

        [Fact]
        public void UseCase_runs_reader_planner_executor_as_single_path()
        {
            var adapter = new FakeExecutionAdapter(scanStartRow: 4) { ScreenUpdating = true };
            var reader = new FakeSnapshotReader(AllWrongTwoGroupCase());
            var writer = new FakeCellWriter();
            var progress = new List<string>();
            bool cancelCalled = false;

            var useCase = new NumberingRefreshUseCase(adapter, reader, writer, null);
            var result = useCase.Execute(new NumberingRefreshCommand
            {
                Table = new object(),
                Document = new object(),
                Alignment = 2,
                Progress = message => progress.Add(message ?? string.Empty),
                IsCancellationRequested = () =>
                {
                    cancelCalled = true;
                    return false;
                },
            });

            Assert.Equal(1, reader.ReadCount);
            Assert.Equal(new[] { Op(4, 1, 3), Op(4, 2, 4) }, writer.Writes.Select(WriteKey).ToArray());
            Assert.Contains(progress, message => message.Contains("从第 4 行开始检查编号"));
            Assert.Contains(progress, message => message.StartsWith("编号刷新完成！", StringComparison.Ordinal));
            Assert.True(cancelCalled);
            Assert.Equal(2, result.Attempted);
            Assert.Equal(2, result.Succeeded);
            Assert.True(adapter.ScreenUpdatingDuringRun);
            Assert.True(adapter.ScreenUpdatingRestored);
            Assert.Equal(2, adapter.AlignmentObserved);
        }

        [Fact]
        public void UseCase_forwards_mapped_alignment_to_every_write()
        {
            var adapter = new FakeExecutionAdapter(scanStartRow: 1);
            var reader = new FakeSnapshotReader(AllWrongTwoGroupCase());
            var writer = new FakeCellWriter();

            var result = new NumberingRefreshUseCase(adapter, reader, writer, null).Execute(
                new NumberingRefreshCommand
                {
                    Table = new object(),
                    Document = new object(),
                    Alignment = 1,
                });

            Assert.Equal(4, result.Attempted);
            Assert.Equal(1, adapter.AlignmentObserved);
            // 台账 D4 裁决：调用方对齐必须逐格到达写入端，刷新路径不得自行决定居中。
            Assert.All(writer.Writes, write =>
                Assert.Equal(WdParagraphAlignment.wdAlignParagraphLeft, write.Alignment));
        }

        [Fact]
        public void UseCase_keeps_captured_scan_start_when_the_live_selection_has_moved()
        {
            var adapter = new FakeExecutionAdapter(scanStartRow: 1);
            var writer = new FakeCellWriter();
            var result = new NumberingRefreshUseCase(adapter,
                new FakeSnapshotReader(AllWrongTwoGroupCase()), writer, null).Execute(
                new NumberingRefreshCommand
                {
                    Table = new object(), Document = new object(), Alignment = 2,
                    ScanStartRow = 4
                });
            Assert.Equal(2, result.Attempted);
            Assert.All(writer.Writes, write => Assert.Equal(4, write.Row));
        }

        [Fact]
        public void Production_adapter_maps_alignment_codes_without_casting()
        {
            // 对齐映射 owner 在生产 adapter：入参 1/2/3 与 WdParagraphAlignment 底值不对应，
            // 数值强转会得到错误枚举，故必须逐个断言生产实现本身（替身委托不能替代）。
            var adapter = new WordNumberingExecutionAdapter();

            Assert.Equal(WdParagraphAlignment.wdAlignParagraphLeft, adapter.ToAlignment(1));
            Assert.Equal(WdParagraphAlignment.wdAlignParagraphCenter, adapter.ToAlignment(2));
            Assert.Equal(WdParagraphAlignment.wdAlignParagraphRight, adapter.ToAlignment(3));
            // 未知取值回落居中，且不得与左/右撞车。
            Assert.Equal(WdParagraphAlignment.wdAlignParagraphCenter, adapter.ToAlignment(0));
        }

        [Fact]
        public void UseCase_pre_cancelled_command_writes_nothing()
        {
            var adapter = new FakeExecutionAdapter(scanStartRow: 1);
            var reader = new FakeSnapshotReader(NumberingRefreshCases.ImageRowWithEmptyDescriptions());
            var writer = new FakeCellWriter();

            var result = new NumberingRefreshUseCase(adapter, reader, writer, null).Execute(
                new NumberingRefreshCommand
                {
                    Table = new object(),
                    Document = new object(),
                    Alignment = 1,
                    IsCancellationRequested = () => true,
                });

            Assert.Empty(writer.Writes);
            Assert.True(result.IsNoOp);
            Assert.Equal(1, adapter.ScreenUpdatingSetCount);
            Assert.True(adapter.ScreenUpdatingRestored);
        }

        [Fact]
        public void UseCase_restores_screen_updating_when_snapshot_read_throws()
        {
            var adapter = new FakeExecutionAdapter(scanStartRow: 1);
            var writer = new FakeCellWriter();

            var result = new NumberingRefreshUseCase(
                adapter,
                new ThrowingSnapshotReader(),
                writer,
                null).Execute(new NumberingRefreshCommand
                {
                    Table = new object(),
                    Document = new object(),
                    Alignment = 2,
                });

            Assert.True(adapter.ScreenUpdatingRestored);
            Assert.Equal(1, adapter.ScreenUpdatingSetCount);
            Assert.Empty(writer.Writes);
            Assert.Single(result.Failures);
            Assert.Contains("无法读取表格快照", result.Failures[0]);
        }

        // ==================== 测试替身 ====================

        private sealed class WriteCall
        {
            internal int Row;
            internal int Column;
            internal int Number;
            internal WdParagraphAlignment Alignment;
            internal object Session;
        }

        private sealed class FakeCellWriter : INumberingCellWriter
        {
            internal readonly List<WriteCall> Writes = new List<WriteCall>();
            internal readonly List<string> Clears = new List<string>();
            internal List<int[]> ThrowOnWrite;

            public NumberingWriteOutcome Write(
                int row,
                int column,
                int number,
                WdParagraphAlignment alignment,
                object nativeSession,
                out string error)
            {
                error = null;
                if (ThrowOnWrite != null && ThrowOnWrite.Any(pair => pair[0] == row && pair[1] == column))
                {
                    throw new InvalidOperationException("COM 拒绝访问");
                }

                Writes.Add(new WriteCall
                {
                    Row = row,
                    Column = column,
                    Number = number,
                    Alignment = alignment,
                    Session = nativeSession,
                });
                return NumberingWriteOutcome.Success;
            }

            public bool TryClearLeadingNumber(int row, int column, out string error)
            {
                error = null;
                Clears.Add(ClearKey(row, column));
                return true;
            }
        }

        private sealed class FakeExecutionAdapter : INumberingRefreshExecutionAdapter
        {
            private readonly int _scanStartRow;

            internal FakeExecutionAdapter(int scanStartRow)
            {
                _scanStartRow = scanStartRow;
            }

            internal bool ScreenUpdating;
            internal bool ScreenUpdatingRestored;
            internal int ScreenUpdatingSetCount;
            internal bool ScreenUpdatingDuringRun;
            internal int AlignmentObserved;

            public int GetScanStartRow(object table)
            {
                return _scanStartRow;
            }

            public void BeginScreenUpdating(object table)
            {
                ScreenUpdatingSetCount++;
                ScreenUpdating = false;
                ScreenUpdatingDuringRun = true;
            }

            public void EndScreenUpdating(object table)
            {
                ScreenUpdatingRestored = true;
            }

            public void PumpUi(object table)
            {
            }

            public WdParagraphAlignment ToAlignment(int alignment)
            {
                AlignmentObserved = alignment;
                // 委托生产实现：映射 owner 只有一个（INV-SOURCE），替身不另写一份 switch。
                return new WordNumberingExecutionAdapter().ToAlignment(alignment);
            }
        }

        private sealed class FakeSnapshotReader : INumberingSnapshotReader
        {
            private readonly NumberingRefreshCase _case;

            internal FakeSnapshotReader(NumberingRefreshCase testCase)
            {
                _case = testCase;
            }

            internal int ReadCount;

            public NumberingSnapshotReadResult ReadRows(object table)
            {
                ReadCount++;
                return new NumberingSnapshotReadResult
                {
                    Rows = _case.Rows,
                    ColumnCount = _case.ColumnCount,
                };
            }
        }

        private sealed class ThrowingSnapshotReader : INumberingSnapshotReader
        {
            public NumberingSnapshotReadResult ReadRows(object table)
            {
                throw new InvalidOperationException("无法读取表格快照");
            }
        }

        // ==================== helpers ====================

        /// <summary>
        /// 两组「图片行→描述行」、全部参与格当前值都错误（NeedsWrite）的用例：
        /// 组 1 在行 1/2，组 2 在行 3/4。用于锁定「光标前只计数不落笔」的执行侧过滤
        /// （NumberingRefreshCases 既有案例含正确值格子，投影为 Skip，不适合该断言）。
        /// </summary>
        private static NumberingRefreshCase AllWrongTwoGroupCase()
        {
            return new NumberingRefreshCase(
                "EQ-ALLWRONG-2GROUP",
                new List<NumberingRefreshRowSnapshot>
                {
                    NumberingRefreshCases.ImageRow(1, 1, 2),
                    NumberingRefreshCases.DescriptionRow(2, "9. 01", "9. 02"),
                    NumberingRefreshCases.ImageRow(3, 1, 2),
                    NumberingRefreshCases.DescriptionRow(4, "9. 03", "9. 04"),
                },
                columnCount: 2);
        }

        private static IReadOnlyList<NumberingRefreshOperation> AllWrongTwoGroupPlan()
        {
            var caseValue = AllWrongTwoGroupCase();
            return NumberingRefreshPlanner.CreatePlan(caseValue.Rows, caseValue.ColumnCount).Operations;
        }

        private static WordNumberingPlanExecutor CreateExecutor(
            INumberingCellWriter writer,
            Func<int, object> nativeSessionFactory = null,
            Action pumpUi = null)
        {
            return new WordNumberingPlanExecutor(
                writer,
                nativeSessionFactory,
                pumpUi ?? (() => { }));
        }

        private static IReadOnlyList<NumberingRefreshOperation> PlanOperations(NumberingRefreshCase testCase)
        {
            return NumberingRefreshPlanner.CreatePlan(testCase.Rows, testCase.ColumnCount).Operations;
        }

        private static string WriteKey(WriteCall write)
        {
            return write.Row + ":" + write.Column + ":" + write.Number;
        }

        private static string ClearKey(int row, int column)
        {
            return "clear:" + row + ":" + column;
        }

        private static string Op(int row, int column, int number)
        {
            return row + ":" + column + ":" + number;
        }
    }
}
