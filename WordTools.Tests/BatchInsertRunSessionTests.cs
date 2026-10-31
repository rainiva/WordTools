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
    /// V2 Task 10：普通插入与续插必须共用同一条运行生命周期。
    ///
    /// 断言的是**顺序与出现次数**，不是内部实现细节：
    /// acquire → prepare → risk → recovery → enter-scope → progress → write-started → execute
    /// → exit-scope → complete → result → dispose-recovery → audit → cleanup
    /// 由 <see cref="BatchInsertRunSession"/> 唯一持有。模式差异只允许通过
    /// <see cref="IBatchInsertModeExecution"/>（执行、异常口径、结果呈现）与
    /// <see cref="IBatchInsertRunPorts"/>（COM 读取、恢复边界、通知、审计、清理）表达。
    ///
    /// 分工口径（用户裁定「差异各自保留、显式建模」）：
    /// 会话负责写入前各闸门的拒绝语义与状态骨架（Rejected / RollbackFailed / Cancelled /
    /// Rollbacked / Error），模式负责结果呈现与更细粒度完成态（Completed / …WithWarnings / …WithFailures）。
    ///
    /// 端口与模式两个替身写入**同一条时间线**（<c>ports.Log</c>），否则跨参与方的顺序无从验证；
    /// 纯呈现调用（进度窗、完成计数）记在 <c>UiActions</c>，避免把两件事混进一条断言。
    /// </summary>
    public sealed class BatchInsertRunSessionTests
    {
        private const string PrepareRejectedMessage = "当前图片行有 2 列，但“每行图片数”设置为 3。";

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Passive_numbering_observations_reach_final_audit_sink_even_after_rollback(bool hasChange, bool fatal)
        {
            var context = (BatchInsertContext)System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(typeof(BatchInsertContext));
            typeof(BatchInsertContext).GetField("<MergedCellRows>k__BackingField", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                .SetValue(context, new List<int>());
            context.NumberingBoundary = new BatchInsertNumberingBoundary();
            if (hasChange) context.NumberingBoundary.PassiveChanges.Add("R8C2: 8 -> 5");
            var outcome = BatchInsertModeOutcome.FromContext(context, !fatal, fatal, fatal ? "boundary failure" : null);
            context.NumberingBoundary.PassiveChanges.Clear();
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log) { OutcomeOverride = outcome };
            var run = new BatchInsertRunSession(ports).Run(BuildRequest(false), null, mode);
            var property = typeof(BatchInsertRunAudit).GetProperty("ObservedPassiveNumberingChanges");
            Assert.NotNull(property);
            var observations = Assert.IsAssignableFrom<IReadOnlyList<string>>(property.GetValue(run.Audit));
            Assert.Equal(hasChange ? new[] { "R8C2: 8 -> 5" } : Array.Empty<string>(), observations);
            Assert.True(Assert.IsAssignableFrom<IList<string>>(observations).IsReadOnly);
            Assert.Equal(fatal, run.Audit.RollbackAttempted);
            Assert.Equal(1, CountOf(ports.Log, "audit"));
            Assert.Same(run.Audit, ports.LastAudit);
            if (fatal) Assert.Equal(BatchInsertRunStatus.Rollbacked, run.Status);
        }

        /// <summary>
        /// 进度窗必须恰好落在「进入运行作用域之后、首次写入之前」：早了会在准备失败时留下
        /// 无人关闭的窗口，晚了则首行插入期间没有可见反馈。两条模式路径在此完全一致。
        /// </summary>
        private static readonly string[] FrozenLifecycle =
        {
            "acquire",
            "prepare",
            "risk",
            "recovery",
            "enter-scope",
            "progress",
            "write-started",
            "execute",
            "exit-scope",
            "complete",
            "result",
            // 恢复边界必须在审计落盘之前释放：否则回滚结果尚未可知就被写进审计记录。
            "dispose-recovery",
            "audit",
            "cleanup",
        };

        // ------------------------------------------------------------ 成功路径

        [Fact]
        public void Normal_success_run_executes_the_shared_lifecycle_in_the_frozen_order()
        {
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(FrozenLifecycle, ports.Log);
            Assert.Equal(BatchInsertRunStatus.Completed, result.Status);
            Assert.False(result.Cancelled);
            Assert.Same(ports.PreparedRun, mode.PreparedSeenFromExecute);
            Assert.Same(ports.PreparedRun, mode.PreparedSeenFromEnterScope);
            Assert.Equal(BatchInsertCancellationPolicy.PreserveCompleted, ports.RecoveryCancellationPolicy);
        }

        [Fact]
        public void Continuation_success_run_uses_the_same_lifecycle_and_only_differs_through_the_mode()
        {
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log) { IsContinuation = true };
            var session = new BatchInsertRunSession(ports);

            session.Run(BuildRequest(continueFromCursor: true), null, mode);

            // 与普通模式逐条同序：这是「不再各自拥有生命周期」的可核对证据。
            Assert.Equal(FrozenLifecycle, ports.Log);
            Assert.True(ports.RiskWasContinuation);
            Assert.Equal(BatchInsertCancellationPolicy.RollbackEntireOperation, ports.RecoveryCancellationPolicy);
        }

        [Fact]
        public void Normal_run_without_structure_mutation_still_opens_one_atomic_undo_scope()
        {
            var ports = new RecordingRunPorts { PlanHasStructureMutation = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(FrozenLifecycle, ports.Log);
            Assert.Equal(1, CountOf(ports.Log, "audit"));
            Assert.Equal(1, CountOf(ports.Log, "cleanup"));
            Assert.True(result.Audit.RollbackRequired);
            Assert.True(result.Audit.WriteStarted);
            Assert.Null(result.Audit.RollbackSucceeded);
        }

        // ------------------------------------------------------------ 取消

        [Fact]
        public void The_column_count_is_live_read_once_before_the_writes_and_once_at_the_end()
        {
            // 第 2 轮评审 M-6：审计的「写前列数」与「收尾列数」都来自端口活读（真实 COM 调用）。
            // 替身按调用次序给出不同读数，钉住次序与次数：读取被挪位、被重复、被跳过都会让本用例变红。
            var ports = new RecordingRunPorts { ColumnReadSequence = new[] { 2, 5 } };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(FrozenLifecycle, ports.Log);
            Assert.Equal(2, result.Audit.ColumnsBefore);
            Assert.Equal(5, result.Audit.ColumnsAfter);
            Assert.True(result.Audit.StructureChanged);
            Assert.Equal(2, ports.ColumnReads);
            Assert.Equal(1, CountOf(ports.Log, "audit"));
        }

        [Fact]
        public void Cancelled_run_completes_the_recovery_scope_with_the_cancelled_flag()
        {
            var ports = new RecordingRunPorts { CancelledAfterExecution = true };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(1, CountOf(ports.Log, "complete"));
            Assert.True(ports.CompleteCancelledFlag);
            Assert.False(ports.CompleteFailedFlag);
            Assert.True(result.Cancelled);
        }

        [Fact]
        public void Cancelled_run_reports_cancelled_status_after_the_result_was_presented()
        {
            var ports = new RecordingRunPorts { CancelledAfterExecution = true };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Cancelled, result.Status);
            // 取消不是失败：已完成的图片按普通模式语义保留。
            Assert.Equal(1, result.SuccessCount);
            Assert.Equal(1, CountOf(ports.Log, "result"));
            Assert.Equal(1, CountOf(ports.Log, "audit"));
            Assert.Equal(1, CountOf(ports.Log, "cleanup"));
        }

        [Fact]
        public void Cancelled_continuation_asks_the_scope_to_roll_the_whole_operation_back()
        {
            var ports = new RecordingRunPorts { CancelledAfterExecution = true };
            var mode = new ScriptedMode(ports.Log) { IsContinuation = true };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: true), null, mode);

            // 取消语义由恢复会话按本模式的取消策略决定；会话必须把结论如实写进审计。
            Assert.True(ports.CompleteCancelledFlag);
            Assert.True(result.Audit.RollbackAttempted);
            Assert.True(result.Audit.RollbackSucceeded == true);
        }

        // ------------------------------------------------------------ 写入前的闸门

        [Fact]
        public void Failed_target_acquisition_stops_before_preparation_and_still_audits_once()
        {
            var ports = new RecordingRunPorts { TargetAvailable = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(new[] { "acquire", "audit", "cleanup" }, ports.Log);
            Assert.Equal(BatchInsertRunStatus.Rejected, result.Status);
            Assert.Equal(0, mode.ExecuteCount);
            Assert.Single(ports.Warnings);
        }

        [Fact]
        public void Failed_target_acquisition_still_records_the_column_count_the_port_had_read()
        {
            // 审计的 ColumnsBefore 必须来自端口当时的真实读数：
            // 目标解析失败时端口读不到表（0），而「已解析但复核失败」已经读到过列数。
            // 会话不能把自己的假设写进收据，否则历史审计口径会在收敛过程中被悄悄改写。
            var ports = new RecordingRunPorts
            {
                TargetAvailable = false,
                ColumnCountWhenTargetUnresolved = 4,
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, new ScriptedMode(ports.Log));

            Assert.Equal(4, result.Audit.ColumnsBefore);
            Assert.False(result.Audit.StructureChanged);
        }

        [Fact]
        public void Silent_acquisition_rejection_keeps_the_cancelled_status_and_shows_nothing()
        {
            // 大批量开工确认被否决：历史行为是「静默退出 + 取消状态」，且已经点过取消标记。
            var ports = new RecordingRunPorts { TargetAvailable = false, NotifiesOnRejection = false, CancelledAfterExecution = true };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, new ScriptedMode(ports.Log));

            Assert.Empty(ports.Warnings);
            Assert.Equal(BatchInsertRunStatus.Cancelled, result.Status);
            Assert.Equal(1, CountOf(ports.Log, "cleanup"));
        }

        [Fact]
        public void Rejected_preparation_stops_before_risk_recovery_progress_and_execution()
        {
            var ports = new RecordingRunPorts { PrepareSucceeds = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(new[] { "acquire", "prepare", "audit", "cleanup" }, ports.Log);
            Assert.Equal(BatchInsertRunStatus.Rejected, result.Status);
            Assert.Equal(PrepareRejectedMessage, result.ErrorMessage);
            Assert.Equal(PrepareRejectedMessage, result.BenchmarkError);
            Assert.Equal(0, mode.ExecuteCount);
            Assert.Single(ports.Warnings);
            Assert.False(result.Audit.WriteStarted);
            Assert.Equal(BatchInsertColumnPolicy.ExactMatch, result.Audit.ColumnPolicy);
        }

        [Fact]
        public void Declined_risk_confirmation_stops_before_the_recovery_scope_is_opened()
        {
            var ports = new RecordingRunPorts { RiskAccepted = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(new[] { "acquire", "prepare", "risk", "audit", "cleanup" }, ports.Log);
            Assert.Equal(BatchInsertRunStatus.Rejected, result.Status);
            Assert.False(result.Audit.RiskConfirmationAccepted);
            Assert.True(result.Audit.RiskConfirmationRequired);
            Assert.Equal(0, mode.ExecuteCount);
        }

        [Fact]
        public void Rejected_risk_confirmation_reports_the_reason_only_where_it_always_did()
        {
            // 显式建模的历史差异（用户裁定：各自保留）：普通模式把拒绝原因写进基准日志，接续模式只写状态。
            var normalPorts = new RecordingRunPorts { RiskAccepted = false };
            var normal = new BatchInsertRunSession(normalPorts)
                .Run(BuildRequest(continueFromCursor: false), null, new ScriptedMode(normalPorts.Log));

            var continuationPorts = new RecordingRunPorts { RiskAccepted = false };
            var continuation = new BatchInsertRunSession(continuationPorts)
                .Run(BuildRequest(continueFromCursor: true), null, new ScriptedMode(continuationPorts.Log) { IsContinuation = true });

            Assert.Equal("未确认表格结构变更", normal.BenchmarkError);
            Assert.Null(continuation.BenchmarkError);
        }

        [Fact]
        public void Target_rejection_keeps_the_benchmark_reason_empty_in_both_modes()
        {
            // 回执保留拒绝原因；基准日志继续遵守既有隐私口径，不记录目标诊断文本。
            var normalPorts = new RecordingRunPorts { TargetAvailable = false };
            var normal = new BatchInsertRunSession(normalPorts)
                .Run(BuildRequest(continueFromCursor: false), null, new ScriptedMode(normalPorts.Log));

            var continuationPorts = new RecordingRunPorts { TargetAvailable = false };
            var continuation = new BatchInsertRunSession(continuationPorts)
                .Run(
                    BuildRequest(continueFromCursor: true),
                    null,
                    new ScriptedMode(continuationPorts.Log) { IsContinuation = true });

            Assert.Equal(BatchInsertRunStatus.Rejected, normal.Status);
            Assert.Null(normal.BenchmarkError);
            Assert.Single(normalPorts.Warnings);
            Assert.Equal(normalPorts.Warnings[0], new BatchInsertAutomationReceipt(normal).Error);
            Assert.Equal(BatchInsertRunStatus.Rejected, continuation.Status);
            Assert.Null(continuation.BenchmarkError);
            Assert.Single(continuationPorts.Warnings);
            Assert.Equal(continuationPorts.Warnings[0], new BatchInsertAutomationReceipt(continuation).Error);
        }

        [Fact]
        public void Cancellation_before_the_target_is_acquired_reports_no_reason()
        {
            var ports = new RecordingRunPorts { TargetAvailable = false, CancelledAfterExecution = true };
            var result = new BatchInsertRunSession(ports)
                .Run(BuildRequest(continueFromCursor: false), null, new ScriptedMode(ports.Log));

            Assert.Equal(BatchInsertRunStatus.Cancelled, result.Status);
            Assert.Null(result.BenchmarkError);
        }

        [Fact]
        public void Recovery_start_failure_writes_the_reason_only_where_it_always_did()
        {
            // 基线证据：普通模式把恢复边界失败原因写进基准日志，接续模式只写状态（与风险确认同一口径）。
            var normalPorts = new RecordingRunPorts { RecoveryStartSucceeds = false };
            var normal = new BatchInsertRunSession(normalPorts)
                .Run(BuildRequest(continueFromCursor: false), null, new ScriptedMode(normalPorts.Log));

            var continuationPorts = new RecordingRunPorts { RecoveryStartSucceeds = false };
            var continuationMode = new ScriptedMode(continuationPorts.Log) { IsContinuation = true };
            var continuation = new BatchInsertRunSession(continuationPorts)
                .Run(BuildRequest(continueFromCursor: true), null, continuationMode);

            Assert.Equal("无法开始撤销记录", normal.BenchmarkError);
            Assert.Null(continuation.BenchmarkError);
            Assert.Equal(BatchInsertRunStatus.Rejected, continuation.Status);
            Assert.Single(continuationPorts.Warnings);
            Assert.Equal(0, continuationMode.ExecuteCount);
            Assert.DoesNotContain("progress", continuationPorts.Log);
        }

        /// <summary>
        /// 退出段自身抛异常（普通模式在此结束编号撤销会话，属 COM 互操作）时：
        /// 退出段仍必须恰好一次，且「本次确实写过」这条审计事实不得因异常而丢失。
        /// </summary>
        [Fact]
        public void A_throwing_exit_scope_runs_once_and_keeps_the_write_started_fact()
        {
            var ports = new RecordingRunPorts { PlanHasStructureMutation = true };
            var mode = new ScriptedMode(ports.Log)
            {
                ThrownFromExitScope = new InvalidOperationException("无法结束编号撤销记录")
            };

            var result = new BatchInsertRunSession(ports)
                .Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(1, CountOf(ports.Log, "exit-scope"));
            Assert.Equal(1, mode.ExecuteCount);
            Assert.True(result.Audit.WriteStarted);
            Assert.Equal(BatchInsertRunStatus.Error, result.Status);
        }

        [Fact]
        public void Risk_confirmation_is_skipped_when_the_plan_needs_no_structural_change()
        {
            var ports = new RecordingRunPorts { RiskRequiresConfirmation = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(0, CountOf(ports.Log, "risk"));
            Assert.Equal(0, ports.ConfirmCallCount);
            Assert.False(result.Audit.RiskConfirmationRequired);
            Assert.Null(result.Audit.RiskConfirmationAccepted);
            Assert.Equal(BatchInsertRunStatus.Completed, result.Status);
        }

        [Fact]
        public void Missing_risk_confirmation_service_rejects_the_run_and_keeps_the_document_untouched()
        {
            var ports = new RecordingRunPorts { RiskConfirmationServiceAvailable = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Rejected, result.Status);
            Assert.False(result.Audit.RiskConfirmationAccepted);
            Assert.Equal(0, mode.ExecuteCount);
            Assert.DoesNotContain("recovery", ports.Log);
        }

        [Fact]
        public void Recovery_start_failure_rejects_before_any_progress_or_execution()
        {
            var ports = new RecordingRunPorts { RecoveryStartSucceeds = false };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(new[] { "acquire", "prepare", "risk", "recovery", "audit", "cleanup" }, ports.Log);
            Assert.Equal(BatchInsertRunStatus.Rejected, result.Status);
            Assert.Equal(0, mode.ExecuteCount);
            Assert.True(result.Audit.RollbackRequired);
            Assert.False(result.Audit.WriteStarted);
        }

        // ------------------------------------------------------------ 执行段异常（第 5 轮评审 C-1）

        [Fact]
        public void An_exception_escaping_the_execution_step_is_a_run_level_error_with_the_raw_message()
        {
            // 基线口径：普通链的上下文组装与执行器构造在外层 try 内、执行器自己的 try 之外
            // （baseline :280-313 → catch :454-474），所以这类异常是「运行级错误」：
            // 原始消息 + 「处理过程中发生错误: 」+ ShowError，不弹完成统计、不呈现结果、基准状态记 Error。
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log)
            {
                ThrownFromExecute = new InvalidOperationException("上下文组装失败"),
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Error, result.Status);
            Assert.Equal("上下文组装失败", result.ErrorMessage);
            Assert.Equal(
                new[] { "处理过程中发生错误: 上下文组装失败" },
                ports.Errors);
            // 运行级错误路径没有结果呈现，也就没有完成统计与关窗（那些都在收尾里做一次）。
            Assert.Equal(0, CountOf(ports.Log, "result"));
            Assert.Empty(ports.UiActions);
            Assert.True(result.Audit.WriteStarted == false,
                "组装期异常发生在首次写入声明之前，审计不得把它说成「已尝试写入」。");
            // 异常不得逃逸出生命周期编排。
            Assert.NotNull(result);
        }

        [Fact]
        public void An_exception_after_the_write_was_declared_keeps_the_write_started_fact_and_still_rolls_back()
        {
            // 声明写入之后才出错：结论仍是运行级错误（基线同一 catch），但恢复边界必须以失败位收口，
            // 且「写入已开始」这个既成事实必须进审计。
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log)
            {
                ThrownFromExecute = new InvalidOperationException("写入中途断开"),
                WriteDeclaredBeforeTheThrow = true,
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Error, result.Status);
            Assert.True(result.Audit.WriteStarted);
            Assert.Equal(1, CountOf(ports.Log, "complete"));
            Assert.True(ports.CompleteFailedFlag);
            Assert.False(ports.CompleteCancelledFlag);
            Assert.Equal(0, CountOf(ports.Log, "result"));
        }

        [Fact]
        public void A_continuation_exception_escaping_the_execution_step_is_a_run_level_error_not_a_failed_continuation_prompt()
        {
            // 基线接续链：组装窗口（:677-705）的异常逃逸到同一个外层 catch（:454），
            // 用户看到的是「处理过程中发生错误: {原始消息}」，不是「本次接续失败。文档已恢复到执行前的状态。」，
            // 基准状态记 Error；台账 I-1 裁定的收口修复只多了「边界被结束」这一项，不改结论语义。
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log)
            {
                IsContinuation = true,
                ThrownFromExecute = new InvalidOperationException("接续上下文组装失败"),
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: true), null, mode);

            Assert.Equal(BatchInsertRunStatus.Error, result.Status);
            Assert.Equal("接续上下文组装失败", result.ErrorMessage);
            Assert.Equal(
                new[] { "处理过程中发生错误: 接续上下文组装失败" },
                ports.Errors);
            Assert.Equal(0, CountOf(ports.Log, "result"));
            Assert.Empty(ports.UiActions);
            Assert.Equal(1, CountOf(ports.Log, "complete"));
            Assert.True(ports.CompleteFailedFlag);
            Assert.False(ports.CompleteCancelledFlag);
            Assert.False(result.Audit.WriteStarted);
        }

        [Fact]
        public void Recoverable_execution_failure_keeps_completed_work_and_does_not_roll_back()
        {
            var ports = new RecordingRunPorts();
            var mode = new ScriptedMode(ports.Log) { Succeeds = false, Fatal = false, Error = "3 张图片未能插入" };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.False(ports.CompleteFailedFlag);
            Assert.False(ports.CompleteCancelledFlag);
            Assert.Equal(BatchInsertRunStatus.CompletedWithFailures, result.Status);
            Assert.Equal(1, CountOf(ports.Log, "result"));
        }

        [Fact]
        public void Fatal_failure_without_structure_mutation_rolls_back_the_atomic_undo_scope()
        {
            var ports = new RecordingRunPorts { PlanHasStructureMutation = false };
            var mode = new ScriptedMode(ports.Log) { Succeeds = false, Fatal = true, Error = "结构损坏" };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Rollbacked, result.Status);
            Assert.True(result.Audit.RollbackRequired);
            Assert.True(result.Audit.RollbackAttempted);
            Assert.True(result.Audit.RollbackSucceeded);
            Assert.Equal(1, CountOf(ports.Log, "result"));
        }

        // ------------------------------------------------------------ 回滚失败

        [Fact]
        public void Rollback_failure_never_presents_a_success_result()
        {
            var ports = new RecordingRunPorts { CompleteSucceeds = false };
            var mode = new ScriptedMode(ports.Log) { Succeeds = false, Fatal = true, Error = "结构损坏" };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.RollbackFailed, result.Status);
            Assert.Equal(1, CountOf(ports.Log, "result"));
            Assert.Equal(1, CountOf(ports.Log, "audit"));
            Assert.Equal(1, CountOf(ports.Log, "cleanup"));
            // 审计必须留下「尝试过回滚且失败」的结论。
            Assert.True(result.Audit.RollbackAttempted);
            Assert.False(result.Audit.RollbackSucceeded);
        }

        [Fact]
        public void Rollback_failure_after_an_exception_still_audits_and_cleans_up_once()
        {
            // 基线 :463-471：运行级错误收口时回滚失败升级为 RollbackFailed，并把两条消息一起给出。
            var ports = new RecordingRunPorts { CompleteSucceeds = false };
            var mode = new ScriptedMode(ports.Log)
            {
                ThrownFromExecute = new InvalidOperationException("写入中断"),
                WriteDeclaredBeforeTheThrow = true,
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.RollbackFailed, result.Status);
            Assert.Equal(1, CountOf(ports.Log, "audit"));
            Assert.Equal(1, CountOf(ports.Log, "cleanup"));
            Assert.Equal(1, CountOf(ports.Log, "exit-scope"));
            Assert.Equal(0, CountOf(ports.Log, "result"));
        }

        [Fact]
        public void Cancellation_does_not_hide_a_failed_rollback()
        {
            var ports = new RecordingRunPorts
            {
                CancelledAfterExecution = true,
                CompleteSucceeds = false,
            };
            var mode = new ScriptedMode(ports.Log) { IsContinuation = true };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: true), null, mode);

            Assert.True(result.Cancelled);
            Assert.Equal(BatchInsertRunStatus.RollbackFailed, result.Status);
            Assert.True(result.Audit.RollbackAttempted);
            Assert.False(result.Audit.RollbackSucceeded);
        }

        [Fact]
        public void Cancellation_does_not_hide_a_run_level_error()
        {
            var ports = new RecordingRunPorts { CancelledAfterExecution = true };
            var mode = new ScriptedMode(ports.Log)
            {
                ThrownFromExecute = new InvalidOperationException("写入中断"),
                WriteDeclaredBeforeTheThrow = true,
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.True(result.Cancelled);
            Assert.Equal(BatchInsertRunStatus.Error, result.Status);
            Assert.True(result.Audit.RollbackAttempted);
            Assert.True(result.Audit.RollbackSucceeded == true);
        }

        [Fact]
        public void Cancellation_does_not_hide_a_fatal_failure_that_was_rolled_back()
        {
            var ports = new RecordingRunPorts { CancelledAfterExecution = true };
            var mode = new ScriptedMode(ports.Log)
            {
                Succeeds = false,
                Fatal = true,
                Error = "结构损坏",
            };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.True(result.Cancelled);
            Assert.Equal(BatchInsertRunStatus.Rollbacked, result.Status);
            Assert.True(result.Audit.RollbackAttempted);
            Assert.True(result.Audit.RollbackSucceeded == true);
        }

        [Fact]
        public void Orchestration_exception_that_rolled_back_cleanly_still_records_the_rollback_in_the_audit()
        {
            // 编排自身出错（这里用进度窗抛异常代表）时，恢复边界必须被结束、
            // 并且「已经尝试过回滚且成功」要落进审计——否则收据会显示文档被改坏却没回滚。
            var ports = new RecordingRunPorts { ThrowOnShowProgress = true };
            var mode = new ScriptedMode(ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Error, result.Status);
            Assert.Equal(1, CountOf(ports.Log, "complete"));
            Assert.Equal(0, mode.ExecuteCount);
            Assert.Equal(1, CountOf(ports.Log, "exit-scope"));
            Assert.True(result.Audit.RollbackAttempted);
            Assert.True(result.Audit.RollbackSucceeded == true);
            Assert.Single(ports.Errors);
        }

        [Fact]
        public void Fatal_failure_after_a_rollback_reports_zeroed_counts_for_audits()
        {
            // 整次回滚后文档与执行前一致：收据不得把「回滚前写入过」读成「保留成功项」。
            var ports = new RecordingRunPorts { InvalidFileCount = 2 };
            var mode = new ScriptedMode(ports.Log) { Succeeds = false, Fatal = true, Error = "结构损坏", FailureCount = 7 };
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.Equal(BatchInsertRunStatus.Rollbacked, result.Status);
            Assert.Equal(0, result.SuccessCount);
            Assert.Equal(2, result.FailureCount);
        }

        // ------------------------------------------------------------ 不变式：各一次

        [Theory]
        [InlineData(Scenario.Succeeded)]
        [InlineData(Scenario.Cancelled)]
        [InlineData(Scenario.TargetRejected)]
        [InlineData(Scenario.PrepareRejected)]
        [InlineData(Scenario.RiskDeclined)]
        [InlineData(Scenario.RecoveryStartFailed)]
        [InlineData(Scenario.ExecutionException)]
        [InlineData(Scenario.RollbackFailed)]
        public void Risk_recovery_completion_audit_and_cleanup_appear_at_most_once_in_every_scenario(Scenario scenario)
        {
            var ports = BuildPortsFor(scenario);
            var mode = BuildModeFor(scenario, ports.Log);
            var session = new BatchInsertRunSession(ports);

            var result = session.Run(BuildRequest(continueFromCursor: false), null, mode);

            Assert.True(CountOf(ports.Log, "risk") <= 1, string.Join("|", ports.Log));
            Assert.True(CountOf(ports.Log, "recovery") <= 1, string.Join("|", ports.Log));
            Assert.True(CountOf(ports.Log, "complete") <= 1, string.Join("|", ports.Log));
            Assert.True(CountOf(ports.Log, "result") <= 1, string.Join("|", ports.Log));
            Assert.Equal(1, CountOf(ports.Log, "audit"));
            Assert.Equal(1, CountOf(ports.Log, "cleanup"));
            // 进入了写入阶段就必然退出一次；闸门拒绝则两者都不发生。
            Assert.Equal(CountOf(ports.Log, "execute"), CountOf(ports.Log, "exit-scope"));
            Assert.Equal(CountOf(ports.Log, "enter-scope"), CountOf(ports.Log, "exit-scope"));
            Assert.NotNull(result);
            Assert.NotNull(result.Audit);
        }

        public enum Scenario
        {
            Succeeded,
            Cancelled,
            TargetRejected,
            PrepareRejected,
            RiskDeclined,
            RecoveryStartFailed,
            ExecutionException,
            RollbackFailed,
        }

        private static RecordingRunPorts BuildPortsFor(Scenario scenario)
        {
            var ports = new RecordingRunPorts();
            switch (scenario)
            {
                case Scenario.Cancelled:
                    ports.CancelledAfterExecution = true;
                    break;
                case Scenario.TargetRejected:
                    ports.TargetAvailable = false;
                    break;
                case Scenario.PrepareRejected:
                    ports.PrepareSucceeds = false;
                    break;
                case Scenario.RiskDeclined:
                    ports.RiskAccepted = false;
                    break;
                case Scenario.RecoveryStartFailed:
                    ports.RecoveryStartSucceeds = false;
                    break;
                case Scenario.RollbackFailed:
                    ports.CompleteSucceeds = false;
                    break;
            }

            return ports;
        }

        private static ScriptedMode BuildModeFor(Scenario scenario, List<string> log)
        {
            switch (scenario)
            {
                case Scenario.ExecutionException:
                    return new ScriptedMode(log)
                    {
                        ThrownFromExecute = new InvalidOperationException("结构异常"),
                        WriteDeclaredBeforeTheThrow = true,
                    };
                case Scenario.RollbackFailed:
                    return new ScriptedMode(log) { Succeeds = false, Fatal = true, Error = "结构异常" };
                default:
                    return new ScriptedMode(log);
            }
        }

        private static int CountOf(List<string> log, string call)
        {
            var count = 0;
            for (var i = 0; i < log.Count; i++)
            {
                if (string.Equals(log[i], call, StringComparison.Ordinal))
                {
                    count++;
                }
            }

            return count;
        }

        private static BatchInsertRequest BuildRequest(bool continueFromCursor)
        {
            return new BatchInsertRequest(
                BatchInsertSourceMode.SelectedFiles,
                @"C:\images",
                new List<BatchInsertGroup>
                {
                    new BatchInsertGroup { Title = "01", Files = new[] { @"C:\images\01.jpg" }, CreateTitleRow = false },
                },
                BatchInsertOptions.Create(imagesPerRow: 2, continueFromCursor: continueFromCursor, minHeight: 4f));
        }

        // ------------------------------------------------------------ 计时冻结

        [Fact]
        public void Freezing_the_telemetry_stops_the_total_watch_and_fills_unset_stage_marks()
        {
            // Freeze 的语义本身：停总表 + 只给从未落值的分段耗时补写。谁在何时调用它是两条链的历史差异，
            // 由架构门禁 `Normal_chain_freezes_the_total_watch_before_presenting` 与端口收尾门禁分别钉住。
            var telemetry = new BatchInsertRunTelemetry(new InsertionPerformanceDiagnostics());
            telemetry.T4 = 0;
            telemetry.T5 = 7;

            telemetry.Freeze();

            Assert.False(telemetry.Total.IsRunning);
            Assert.Equal(telemetry.Stage.ElapsedMilliseconds, telemetry.T4);
            Assert.Equal(7L, telemetry.T5);
        }

        [Fact]
        public void Reading_the_elapsed_total_does_not_stop_the_total_watch()
        {
            // getter 必须是纯读：停表与否由调用点显式决定（普通链在呈现段 Freeze，接续链在收尾 Freeze），
            // 把 stopwatch.Stop() 藏进读取属性里会让「谁读了耗时」间接改写口径，正是第 2 轮评审 I-2 的样式诉求。
            // 基线口径本身是两条链不同（普通链 :399 停、接续链 finally :502 停），由架构门禁分别钉住。
            var telemetry = new BatchInsertRunTelemetry(new InsertionPerformanceDiagnostics());

            var first = telemetry.ElapsedTotalSeconds;
            System.Threading.Thread.Sleep(30);
            var second = telemetry.ElapsedTotalSeconds;

            Assert.True(telemetry.Total.IsRunning, "读取 ElapsedTotalSeconds 后总秒表必须仍在运行：停表唯一权属于 Freeze()。");
            Assert.True(second >= first, "未冻结时读取必须反映真实流逝时间。");

            telemetry.Freeze();

            Assert.False(telemetry.Total.IsRunning);
            var frozen = telemetry.ElapsedTotalSeconds;
            System.Threading.Thread.Sleep(30);
            Assert.Equal(frozen, telemetry.ElapsedTotalSeconds);
        }

        [Fact]
        public void Freezing_the_telemetry_twice_does_not_move_a_frozen_reading()
        {
            var telemetry = new BatchInsertRunTelemetry(new InsertionPerformanceDiagnostics());
            telemetry.Freeze();
            var first = telemetry.ElapsedTotalSeconds;
            var firstT4 = telemetry.T4;

            System.Threading.Thread.Sleep(30);
            telemetry.Freeze();

            Assert.Equal(first, telemetry.ElapsedTotalSeconds);
            Assert.Equal(firstT4, telemetry.T4);
        }

        // ------------------------------------------------------------ 记录型替身

        private sealed class RecordingRunPorts : IBatchInsertRunPorts
        {
            internal readonly List<string> Log = new List<string>();
            internal readonly List<string> UiActions = new List<string>();
            internal readonly List<string> Warnings = new List<string>();
            internal readonly List<string> Errors = new List<string>();
            internal readonly List<string> Informations = new List<string>();
            internal readonly List<NumberingOperationResult> NumberingResults = new List<NumberingOperationResult>();

            internal bool PrepareSucceeds = true;
            internal bool TargetAvailable = true;
            internal bool NotifiesOnRejection = true;
            internal bool RiskRequiresConfirmation = true;
            internal bool RiskAccepted = true;
            internal bool RiskConfirmationServiceAvailable = true;
            internal bool PlanHasStructureMutation = true;
            internal bool RecoveryStartSucceeds = true;
            internal bool CompleteSucceeds = true;
            internal bool CancelledAfterExecution;
            internal int InvalidFileCount;
            internal int ColumnCountWhenTargetUnresolved;
            internal bool ThrowOnShowProgress;

            internal int ConfirmCallCount;
            internal bool RiskWasContinuation;
            internal bool CompleteCancelledFlag;
            internal bool CompleteFailedFlag;
            internal int ColumnReads;
            internal int[] ColumnReadSequence;
            internal BatchInsertCancellationPolicy RecoveryCancellationPolicy;
            internal BatchInsertPreparedRun PreparedRun;
            internal BatchInsertRunAudit LastAudit;

            public bool TryAcquireTarget(
                BatchInsertRequest request,
                BatchInsertTarget preResolvedTarget,
                out BatchInsertTarget target,
                out string rejection,
                out bool notify)
            {
                Log.Add("acquire");
                target = null;
                notify = NotifiesOnRejection;
                if (!TargetAvailable)
                {
                    rejection = "光标不在可插图的表格行内，未做任何修改。";
                    return false;
                }

                rejection = null;
                return true;
            }

            public int ReadTargetColumnCount()
            {
                // 第 2 轮评审 M-6：列数是真实 COM 活读，「写前读」与「收尾读」必须可区分、次数可核对，
                // 否则把 ColumnsBefore 的读取挪到写入之后也不会有任何用例变红。
                var nth = ColumnReads++;
                if (ColumnReadSequence != null && nth < ColumnReadSequence.Length)
                {
                    return ColumnReadSequence[nth];
                }

                return TargetAvailable ? 2 : ColumnCountWhenTargetUnresolved;
            }

            public bool TryPrepare(
                BatchInsertRequest request,
                BatchInsertTarget target,
                out BatchInsertPreparedRun prepared,
                out string error,
                out BatchInsertColumnAction columnAction)
            {
                Log.Add("prepare");
                columnAction = BatchInsertColumnAction.Keep;
                if (!PrepareSucceeds)
                {
                    prepared = null;
                    error = PrepareRejectedMessage;
                    return false;
                }

                var built = PreparedRun;
                if (built == null)
                {
                    built = BuildPreparedRun(PlanHasStructureMutation);
                    PreparedRun = built;
                }

                prepared = built;
                error = null;
                return true;
            }

            public BatchInsertRiskSummary DescribeRisk(
                BatchInsertPreparedRun prepared,
                BatchInsertTarget target,
                bool isContinuation)
            {
                // 只控制 RequiresConfirmation：它由「计划需要插入多少行」决定。
                var insertedImageRows = RiskRequiresConfirmation ? 1 : 0;
                return RiskSummaryFactory.Create(isContinuation, 1, 1, 1, insertedImageRows, 0);
            }

            public bool ConfirmRisk(BatchInsertRiskSummary riskSummary)
            {
                Log.Add("risk");
                RiskWasContinuation = riskSummary.IsContinuation;
                ConfirmCallCount++;
                if (!RiskConfirmationServiceAvailable)
                {
                    return false;
                }

                return RiskAccepted;
            }

            public bool TryBeginRecovery(
                BatchInsertCancellationPolicy cancellationPolicy,
                out IBatchInsertRecoveryScope recovery,
                out string error)
            {
                Log.Add("recovery");
                RecoveryCancellationPolicy = cancellationPolicy;
                if (!RecoveryStartSucceeds)
                {
                    recovery = null;
                    error = "无法开始撤销记录";
                    return false;
                }

                error = null;
                recovery = new RecordingRecoveryScope(this, cancellationPolicy);
                return true;
            }

            public bool IsCancelled => CancelledAfterExecution;

            public void ShowProgress()
            {
                Log.Add("progress");
                if (ThrowOnShowProgress)
                {
                    throw new InvalidOperationException("进度窗创建失败");
                }
            }

            public void ShowCompletion(int successCount, int failureCount, double elapsedSeconds)
            {
                UiActions.Add("completion:" + successCount + "/" + failureCount);
            }

            public void CloseProgress()
            {
                UiActions.Add("close-progress");
            }

            public void ShowWarning(string message)
            {
                Warnings.Add(message);
            }

            public void ShowInformation(string message)
            {
                Informations.Add(message);
            }

            public void ShowNumberingResult(NumberingOperationResult result)
            {
                UiActions.Add("numbering-result");
            }

            public void ShowError(string message)
            {
                Errors.Add(message);
            }

            public void RecordAudit(BatchInsertRunAudit audit)
            {
                Log.Add("audit");
                LastAudit = audit;
            }

            public void CompleteRun(BatchInsertRunResult result)
            {
                Log.Add("cleanup");
            }

            private BatchInsertPreparedRun BuildPreparedRun(bool withStructureMutation)
            {
                var mutations = withStructureMutation
                    ? new List<PlannedTableMutation>
                    {
                        new PlannedTableMutation(PlannedTableMutationKind.FixColumnWidth),
                    }
                    : new List<PlannedTableMutation>();

                var plan = new BatchInsertPlan(
                    rowInsertions: null,
                    images: new List<PlannedImagePlacement>
                    {
                        new PlannedImagePlacement(1, 1, @"C:\images\01.jpg", 0),
                    },
                    descriptions: new List<PlannedCellWrite>(),
                    numberings: new List<PlannedCellWrite>(),
                    naWrites: new List<PlannedCellWrite>(),
                    tableMutations: mutations,
                    requiredColumnCount: 2);

                return new BatchInsertPreparedRun(
                    plan,
                    new List<BatchInsertPlanningGroup>(),
                    InvalidFiles(),
                    ColumnShape(2),
                    columnAction: BatchInsertColumnAction.Keep);
            }

            private List<(string fileName, string errorReason)> InvalidFiles()
            {
                var invalid = new List<(string, string)>();
                for (var i = 0; i < InvalidFileCount; i++)
                {
                    invalid.Add(("missing-" + i + ".jpg", "文件不存在"));
                }

                return invalid;
            }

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
            /// 恢复边界替身：镜像真实 <see cref="BatchInsertRecoverySession"/> 的语义——
            /// 失败一定回滚；取消是否回滚取决于本会话的取消策略。
            /// </summary>
            private sealed class RecordingRecoveryScope : IBatchInsertRecoveryScope
            {
                private readonly RecordingRunPorts _ports;
                private readonly BatchInsertCancellationPolicy _cancellationPolicy;

                internal RecordingRecoveryScope(RecordingRunPorts ports, BatchInsertCancellationPolicy cancellationPolicy)
                {
                    _ports = ports;
                    _cancellationPolicy = cancellationPolicy;
                }

                public bool RollbackAttempted { get; private set; }

                public bool RollbackSucceeded { get; private set; }

                public void RecordWrite()
                {
                    _ports.Log.Add("write-started");
                }

                public bool TryComplete(bool cancelled, bool failed, out string error)
                {
                    _ports.Log.Add("complete");
                    _ports.CompleteCancelledFlag = cancelled;
                    _ports.CompleteFailedFlag = failed;

                    var rollsBack = failed
                        || (cancelled && _cancellationPolicy == BatchInsertCancellationPolicy.RollbackEntireOperation);
                    if (rollsBack)
                    {
                        RollbackAttempted = true;
                        RollbackSucceeded = _ports.CompleteSucceeds;
                    }

                    if (rollsBack && !_ports.CompleteSucceeds)
                    {
                        error = "ROLLBACK_FAILED: undo 不可用";
                        return false;
                    }

                    error = null;
                    return true;
                }

                public void Dispose()
                {
                    _ports.Log.Add("dispose-recovery");
                }
            }
        }

        /// <summary>
        /// 模式替身：把「模式差异」限制在进入/退出、执行、异常口径与结果呈现上。
        /// </summary>
        private sealed class ScriptedMode : IBatchInsertModeExecution
        {
            private readonly List<string> _log;

            internal ScriptedMode(List<string> log)
            {
                _log = log;
            }

            internal bool IsContinuation;
            internal bool Succeeds = true;
            internal bool Fatal;
            internal string Error;
            internal Exception ThrownFromExecute;
            internal bool WriteDeclaredBeforeTheThrow;
            internal Exception ThrownFromExitScope;
            internal int FailureCount = 1;
            internal BatchInsertModeOutcome OutcomeOverride;

            internal int ExecuteCount;
            internal BatchInsertPreparedRun PreparedSeenFromExecute;
            internal BatchInsertPreparedRun PreparedSeenFromEnterScope;

            public BatchInsertCancellationPolicy CancellationPolicy
            {
                get
                {
                    return IsContinuation
                        ? BatchInsertCancellationPolicy.RollbackEntireOperation
                        : BatchInsertCancellationPolicy.PreserveCompleted;
                }
            }

            public bool ReportsRejectionReasonInBenchmark
            {
                get { return !IsContinuation; }
            }

            public string NewRowShape
            {
                get { return BatchInsertNewRowShape.NotNeeded; }
            }

            public void EnterRunScope(BatchInsertRunResult run, BatchInsertPreparedRun prepared)
            {
                // 会话必须在进入段就把准备好的运行交给模式：接续模式在这里组装上下文与执行器，
                // prepared 传丢了只会在后续呈现阶段才炸，所以在这里当场钉住传入实例。
                PreparedSeenFromEnterScope = prepared;
                _log.Add("enter-scope");
            }

            public void ExitRunScope(BatchInsertRunResult run)
            {
                _log.Add("exit-scope");
                if (ThrownFromExitScope != null)
                {
                    throw ThrownFromExitScope;
                }
            }

            public BatchInsertModeOutcome Execute(
                BatchInsertRunResult run,
                BatchInsertPreparedRun prepared,
                IBatchInsertWriteMarker writes)
            {
                ExecuteCount++;
                PreparedSeenFromExecute = prepared;
                if (WriteDeclaredBeforeTheThrow || ThrownFromExecute == null)
                {
                    writes.RecordWrite();
                }

                _log.Add("execute");
                if (ThrownFromExecute != null)
                {
                    // 默认按「组装期异常」处理：模式还没来得及声明「写入已开始」。
                    throw ThrownFromExecute;
                }

                return BuildOutcome();
            }

            public void PresentResult(BatchInsertRunResult run, BatchInsertModeOutcome outcome)
            {
                _log.Add("result");
                if (outcome == null || outcome.FatalFailure || run.Cancelled)
                {
                    // 致命失败与取消的口径由会话给出，模式不改写。
                    return;
                }

                run.Status = outcome.FailureCount > 0
                    ? BatchInsertRunStatus.CompletedWithFailures
                    : BatchInsertRunStatus.Completed;
            }

            private BatchInsertModeOutcome BuildOutcome()
            {
                if (OutcomeOverride != null) return OutcomeOverride;
                return new BatchInsertModeOutcome
                {
                    Succeeded = Succeeds,
                    FatalFailure = Fatal,
                    Error = Error,
                    SuccessCount = Succeeds ? 1 : 0,
                    FailureCount = Succeeds ? 0 : FailureCount,
                };
            }
        }
    }

    /// <summary>
    /// <see cref="BatchInsertRiskSummary"/> 的构造入口。它的构造函数是 internal 且要求
    /// 「插入了多少行」，测试需要独立控制风险闸门，因此经此单一工厂转调。
    /// </summary>
    internal static class RiskSummaryFactory
    {
        internal static BatchInsertRiskSummary Create(
            bool isContinuation,
            int startRow,
            int startColumn,
            int imageCount,
            int insertedImageRows,
            int insertedDescriptionRows)
        {
            return new BatchInsertRiskSummary(
                isContinuation,
                startRow,
                startColumn,
                imageCount,
                insertedImageRows,
                insertedDescriptionRows);
        }
    }
}
