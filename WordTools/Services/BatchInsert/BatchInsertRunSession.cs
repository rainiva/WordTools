using System;
using System.Collections.Generic;
using WordTools.Services.Numbering;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 一次运行的「与 Word/用户交互」的全部出口。
    ///
    /// 会话只能通过这些端口触达外部世界，因此会话本身可脱离 COM 穷举测试；
    /// 反过来，任何想新增「第 N 处弹提示 / 第 M 处读表格」的代码都必须先扩端口，
    /// 从而被强制经过唯一生命周期的审查。
    /// </summary>
    internal interface IBatchInsertRunPorts
    {
        /// <summary>
        /// 解析并复核目标表格（含文件计数、大批量开工确认）。
        /// 返回 false 表示首次写入之前就要停止；<paramref name="notify"/> 为 false 时
        /// 会话不弹提示（大批量确认被否决的历史行为是静默退出并按取消记账）。
        /// </summary>
        bool TryAcquireTarget(
            BatchInsertRequest request,
            BatchInsertTarget preResolvedTarget,
            out BatchInsertTarget target,
            out string rejection,
            out bool notify);

        /// <summary>审计用的整表列数；不可用时返回 0 并由审计口径回落。</summary>
        int ReadTargetColumnCount();

        /// <summary>写前准备：文件校验 → 只读快照 → 列形判定 → 纯计划。</summary>
        bool TryPrepare(
            BatchInsertRequest request,
            BatchInsertTarget target,
            out BatchInsertPreparedRun prepared,
            out string error,
            out BatchInsertColumnAction columnAction);

        /// <summary>把计划翻译成高风险结构变更摘要（含起行列号）。</summary>
        BatchInsertRiskSummary DescribeRisk(
            BatchInsertPreparedRun prepared,
            BatchInsertTarget target,
            bool isContinuation);

        /// <summary>向用户确认结构变更；确认服务缺失一律视为拒绝。是否接续由摘要自己携带。</summary>
        bool ConfirmRisk(BatchInsertRiskSummary riskSummary);

        /// <summary>建立撤销记录边界；失败即拒绝，绝不带着无边界的状态写入。</summary>
        bool TryBeginRecovery(
            BatchInsertCancellationPolicy cancellationPolicy,
            out IBatchInsertRecoveryScope recovery,
            out string error);

        /// <summary>ESC 或进度窗取消。</summary>
        bool IsCancelled { get; }

        void ShowProgress();

        void ShowCompletion(int successCount, int failureCount, double elapsedSeconds);

        void CloseProgress();

        void ShowWarning(string message);

        void ShowInformation(string message);

        /// <summary>编号操作结果的呈现交给共享呈现器，标题与文案由该呈现器自己的合同决定。</summary>
        void ShowNumberingResult(NumberingOperationResult result);

        void ShowError(string message);

        void RecordAudit(BatchInsertRunAudit audit);

        /// <summary>收尾：恢复记录兜底结束、高性能模式退出、进度窗关闭、基准日志落盘。</summary>
        void CompleteRun(BatchInsertRunResult result);
    }

    /// <summary>
    /// 操作级恢复边界。语义由 <see cref="BatchInsertRecoverySession"/> 实现：
    /// 失败一律整次回滚，取消按 <see cref="BatchInsertCancellationPolicy"/> 决定。
    /// </summary>
    internal interface IBatchInsertRecoveryScope : IDisposable
    {
        /// <summary>标记本次已经产生真实文档写入；只有在此之后才允许回滚。</summary>
        void RecordWrite();

        bool TryComplete(bool cancelled, bool failed, out string error);

        bool RollbackAttempted { get; }

        bool RollbackSucceeded { get; }
    }

    /// <summary>
    /// 模式唯一的写入声明权：只允许标记「写入已开始」。
    /// 恢复边界的结束、回滚与释放都归会话持有，模式拿不到 <see cref="IBatchInsertRecoveryScope"/>。
    /// </summary>
    internal interface IBatchInsertWriteMarker
    {
        void RecordWrite();
    }

    /// <summary>
    /// 批量插图的唯一运行生命周期。
    ///
    /// 固定时序：acquire → prepare → risk → recovery → enter-scope → progress →
    /// write-started → execute → exit-scope → complete → result → dispose-recovery →
    /// audit → cleanup（由 BatchInsertRunSessionTests 的冻结序列钉住）。
    /// 普通与接续模式共用本类，模式差异只能经 <see cref="IBatchInsertModeExecution"/>
    /// 与 <see cref="IBatchInsertRunPorts"/> 表达；<c>BatchInsertRunCoordinator</c>
    /// 从此不再拥有第二条写入路径。
    /// </summary>
    internal sealed class BatchInsertRunSession
    {
        private readonly IBatchInsertRunPorts _ports;

        internal BatchInsertRunSession(IBatchInsertRunPorts ports)
        {
            _ports = ports ?? throw new ArgumentNullException(nameof(ports));
        }

        /// <summary>参数无效时抛出异常；运行期闸门、致命失败与回滚失败均以 <see cref="BatchInsertRunResult"/> 返回，且审计与收尾各执行一次。
        /// </summary>
        internal BatchInsertRunResult Run(
            BatchInsertRequest request,
            BatchInsertTarget preResolvedTarget,
            IBatchInsertModeExecution mode)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            if (mode == null)
            {
                throw new ArgumentNullException(nameof(mode));
            }

            var run = new BatchInsertRunResult(request);
            var audit = new RunAuditState();
            var isContinuation = request.IsContinuation;
            BatchInsertPreparedRun prepared = null;
            IBatchInsertRecoveryScope boundary = null;
            var entered = false;

            try
            {
                // 1) 目标与开工：全部发生在首次写入之前。
                BatchInsertTarget target;
                string rejection;
                bool notify;
                if (!_ports.TryAcquireTarget(request, preResolvedTarget, out target, out rejection, out notify))
                {
                    // 端口可能已经读到过列数（解析成功后复核失败）：收据必须照实记录，
                    // 读不到时端口自己返回 0，会话不做任何假设。
                    audit.ColumnsBefore = _ports.ReadTargetColumnCount();
                    run.Status = _ports.IsCancelled
                        ? BatchInsertRunStatus.Cancelled
                        : BatchInsertRunStatus.Rejected;
                    // 自动化需要具体拒绝原因；基准日志仍不记录可能含文档信息的目标诊断。
                    run.ErrorMessage = rejection;
                    // 基线口径：目标失败只提示用户，原因文本从不进基准日志（两种模式一致）。
                    if (notify && !string.IsNullOrEmpty(rejection))
                    {
                        _ports.ShowWarning(rejection);
                    }

                    return run;
                }

                audit.ColumnsBefore = _ports.ReadTargetColumnCount();

                // 2) 写前准备。
                string prepareError;
                BatchInsertColumnAction columnAction;
                if (!_ports.TryPrepare(request, target, out prepared, out prepareError, out columnAction))
                {
                    audit.ColumnPolicy = MapColumnPolicy(columnAction);
                    return Reject(run, BatchInsertRunStatus.Rejected, prepareError, prepareError);
                }

                audit.ColumnPolicy = MapColumnPolicy(columnAction);

                // 3) 结构变更确认：必须发生在恢复边界与任何写入之前。
                var risk = _ports.DescribeRisk(prepared, target, isContinuation);
                if (risk.RequiresConfirmation)
                {
                    audit.RiskConfirmationRequired = true;
                    if (!_ports.ConfirmRisk(risk))
                    {
                        audit.RiskConfirmationAccepted = false;
                        // 历史差异（各自保留）：只有普通模式把原因写进基准日志。
                        var benchmarkError = mode.ReportsRejectionReasonInBenchmark ? "未确认表格结构变更" : null;
                        return Reject(
                            run,
                            BatchInsertRunStatus.Rejected,
                            "未确认表格结构变更，已停止且未做任何修改。",
                            benchmarkError);
                    }

                    audit.RiskConfirmationAccepted = true;
                }

                // 4) 每次写入都建立一个 Word 自定义撤销记录：结构变化、图片、描述和编号
                //    必须作为同一个用户操作提交，否则普通模式在现有行内写入时一次 Ctrl+Z
                //    只能撤销最后一个 COM 原子动作。普通模式取消仍由 PreserveCompleted 提交已完成项。
                audit.RollbackRequired = true;
                string recoveryError;
                if (!_ports.TryBeginRecovery(mode.CancellationPolicy, out boundary, out recoveryError))
                {
                    return Reject(
                        run,
                        BatchInsertRunStatus.Rejected,
                        "无法开始撤销记录，已停止且未做任何修改：" + recoveryError,
                        mode.ReportsRejectionReasonInBenchmark ? recoveryError : null);
                }

                var scope = new WriteTrackingScope(boundary, audit);

                // 5) 进入写入阶段。退出段恰好一次由 entered 标志保证（catch 只在尚未退出时补做）；
                //    标记先于 EnterRunScope，进入段自身出错时也必须执行退出段。
                entered = true;
                mode.EnterRunScope(run, prepared);
                _ports.ShowProgress();

                // 这里刻意不再设第二层捕获网：基线两条链都只在 executor.Execute 外面套 try，
                // 逃逸出 Execute 的异常（上下文组装、执行器构造）属运行级错误，必须落到下面的 catch。
                var outcome = mode.Execute(run, prepared, scope);
                if (outcome == null)
                {
                    // Execute 未给出结论（不应发生）：按致命失败处理，宁可回滚不可误报成功。
                    outcome = new BatchInsertModeOutcome { Succeeded = false, FatalFailure = true };
                }

                ApplyOutcome(run, outcome);
                run.Cancelled = _ports.IsCancelled;

                // 退出段紧随执行段：退出段抛异常时 catch 分支不得二次调用它。
                try { mode.ExitRunScope(run); } finally { entered = false; }

                // 6) 结束恢复边界：回滚失败是发布阻断级错误，直接返回。
                if (boundary != null)
                {
                    string completionError;
                    if (!boundary.TryComplete(run.Cancelled, outcome.FatalFailure, out completionError))
                    {
                        audit.RollbackAttempted = boundary.RollbackAttempted;
                        audit.RollbackSucceeded = boundary.RollbackSucceeded;
                        run.Status = BatchInsertRunStatus.RollbackFailed;
                        run.ErrorMessage = completionError;
                        run.BenchmarkError = completionError;
                        mode.PresentResult(run, outcome);
                        return run;
                    }

                    audit.RollbackAttempted = boundary.RollbackAttempted;
                    audit.RollbackSucceeded = boundary.RollbackAttempted
                        ? (bool?)boundary.RollbackSucceeded
                        : null;
                }

                if (outcome.FatalFailure)
                {
                    run.Status = boundary != null
                        ? BatchInsertRunStatus.Rollbacked
                        : BatchInsertRunStatus.Error;
                    run.ErrorMessage = outcome.Error;
                    run.BenchmarkError = outcome.Error;
                    if (boundary != null)
                    {
                        // 已整次回滚：既没有成功项，也不得把回滚前的写入记成保留项。
                        run.SuccessCount = 0;
                        run.FailureCount = prepared.InvalidFiles.Count;
                    }

                    mode.PresentResult(run, outcome);
                    return run;
                }

                // 7) 完成态：会话给出骨架，模式在呈现时按执行期告警细化。
                run.Status = run.Cancelled ? BatchInsertRunStatus.Cancelled : BatchInsertRunStatus.Completed;
                mode.PresentResult(run, outcome);
                return run;
            }
            catch (Exception ex)
            {
                // 运行级错误（端口抛异常、执行段未捕获的组装期异常）：与历史一致，先尝试整次回滚再报错。
                run.Status = BatchInsertRunStatus.Error;
                run.ErrorMessage = ex.Message;
                run.BenchmarkError = ex.Message;
                if (entered)
                {
                    entered = false;
                    SafeExit(mode, run);
                }

                if (boundary != null)
                {
                    string rollbackError;
                    if (!boundary.TryComplete(false, true, out rollbackError))
                    {
                        audit.RollbackAttempted = boundary.RollbackAttempted;
                        audit.RollbackSucceeded = boundary.RollbackSucceeded;
                        run.Status = BatchInsertRunStatus.RollbackFailed;
                        run.BenchmarkError = rollbackError;
                        _ports.ShowError(
                            "处理过程中发生错误，且未能恢复到执行前状态，请手工检查文档：\n"
                            + ex.Message + "\n" + rollbackError);
                        return run;
                    }
                }

                _ports.ShowError(string.Format("处理过程中发生错误: {0}", ex.Message));
                return run;
            }
            finally
            {
                // 兜底：不把 Word 的撤销记录留在打开状态。已提交/回滚过时 Dispose 是空操作。
                if (boundary != null)
                {
                    try
                    {
                        boundary.Dispose();
                    }
                    catch (Exception)
                    {
                        // 收尾释放失败不得掩盖运行结论；基准日志仍会反映本次状态。
                    }

                    // 走异常路径时上面没有机会抄写回滚结论，但它同样是审计事实。
                    if (!audit.RollbackAttempted)
                    {
                        audit.RollbackAttempted = boundary.RollbackAttempted;
                        audit.RollbackSucceeded = boundary.RollbackAttempted
                            ? (bool?)boundary.RollbackSucceeded
                            : null;
                    }
                }

                run.Audit = audit.Build(_ports.ReadTargetColumnCount(), mode.NewRowShape, run.ObservedPassiveNumberingChanges);
                _ports.RecordAudit(run.Audit);
                if (_ports.IsCancelled)
                {
                    run.Cancelled = true;
                    // 取消是并行信号，不得覆盖需要人工检查文档的执行或恢复结论。
                    if (run.Status != BatchInsertRunStatus.RollbackFailed && run.Status != BatchInsertRunStatus.Rollbacked && run.Status != BatchInsertRunStatus.Error) run.Status = BatchInsertRunStatus.Cancelled;
                }

                _ports.CompleteRun(run);
            }
        }

        private static void SafeExit(IBatchInsertModeExecution mode, BatchInsertRunResult run)
        {
            try
            {
                mode.ExitRunScope(run);
            }
            catch (Exception)
            {
                // 退出段本身不得覆盖原始失败。
            }
        }

        private static void ApplyOutcome(BatchInsertRunResult run, BatchInsertModeOutcome outcome)
        {
            run.SuccessCount = outcome.SuccessCount;
            run.FailureCount = outcome.FailureCount;
            run.ProcessedCount = outcome.ProcessedCount;
            run.MergedCellCount = outcome.MergedCellCount;
            run.InsertedOwnedRowCount = outcome.InsertedOwnedRowCount;
            run.NormalizedOwnedRowCount = outcome.NormalizedOwnedRowCount;
            run.ObservedPassiveNumberingChanges = BatchInsertRunAudit.SnapshotObservedChanges(outcome.ObservedPassiveNumberingChanges);
        }

        private BatchInsertRunResult Reject(BatchInsertRunResult run, string status, string message, string benchmarkError)
        {
            run.Status = status;
            run.ErrorMessage = message;
            run.BenchmarkError = benchmarkError;
            if (!string.IsNullOrEmpty(message))
            {
                _ports.ShowWarning(message);
            }

            return run;
        }

        /// <summary>
        /// 列形动作到审计字段的映射。拒绝路径同样要写出真实策略，
        /// 否则收据无法区分「精确匹配」与两种拒绝。
        /// </summary>
        private static string MapColumnPolicy(BatchInsertColumnAction columnAction)
        {
            switch (columnAction)
            {
                case BatchInsertColumnAction.RejectMismatch:
                    return BatchInsertColumnPolicy.RejectMismatch;
                case BatchInsertColumnAction.RejectUndetermined:
                    return BatchInsertColumnPolicy.RejectUndetermined;
                default:
                    return BatchInsertColumnPolicy.ExactMatch;
            }
        }

        /// <summary>
        /// 恢复边界的写入跟踪包装。没有恢复边界时同样提供该对象，
        /// 使「是否已经写入」成为生命周期自身的事实，而不是执行器的额外约定。
        /// </summary>
        private sealed class WriteTrackingScope : IBatchInsertWriteMarker
        {
            private readonly IBatchInsertRecoveryScope _inner;
            private readonly RunAuditState _audit;

            internal WriteTrackingScope(IBatchInsertRecoveryScope inner, RunAuditState audit)
            {
                _inner = inner;
                _audit = audit;
            }

            public void RecordWrite()
            {
                // 「写入已开始」在声明的那一刻就是既成事实：执行段之后抛异常也不能丢（基线 :318-320 同位）。
                _audit.WriteStarted = true;
                _inner?.RecordWrite();
            }
        }

        /// <summary>
        /// 单次运行的审计状态累加器。字段由真实执行路径写入，
        /// 收尾时统一换算成 <see cref="BatchInsertRunAudit"/>。
        /// </summary>
        private sealed class RunAuditState
        {
            internal string ColumnPolicy = BatchInsertColumnPolicy.ExactMatch;
            internal int ColumnsBefore;
            internal bool RiskConfirmationRequired;
            internal bool? RiskConfirmationAccepted;
            internal bool RollbackRequired;
            internal bool RollbackAttempted;
            internal bool? RollbackSucceeded;
            internal bool WriteStarted;

            internal BatchInsertRunAudit Build(int columnsAfter, string newRowShape, IEnumerable<string> observedPassiveNumberingChanges)
            {
                if (columnsAfter <= 0)
                {
                    columnsAfter = ColumnsBefore;
                }

                // 「已恢复的新行列形又被回滚撤销」是对外可审计的独立结论：
                // 只有确实执行过恢复、又确实回滚成功时才记 rolled-back；
                // 其余情况原样上报执行期记录的处置。
                var shape = string.IsNullOrEmpty(newRowShape) ? BatchInsertNewRowShape.NotNeeded : newRowShape;
                if (string.Equals(shape, BatchInsertNewRowShape.NormalizedOwnedRow, StringComparison.Ordinal)
                    && RollbackAttempted
                    && RollbackSucceeded == true)
                {
                    shape = BatchInsertNewRowShape.RolledBack;
                }

                return new BatchInsertRunAudit(
                    ColumnPolicy,
                    ColumnsBefore,
                    columnsAfter,
                    columnsAfter != ColumnsBefore,
                    RiskConfirmationRequired,
                    RiskConfirmationAccepted,
                    RollbackRequired,
                    RollbackAttempted,
                    RollbackSucceeded,
                    WriteStarted,
                    shape,
                    observedPassiveNumberingChanges);
            }
        }
    }
}
