using System;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;

namespace WordTools.Services
{
    /// <summary>本次运行是否需要操作级恢复边界。</summary>
    internal enum BatchInsertRecoveryMode
    {
        /// <summary>生产批插的统一模式：所有文档写入都进入同一个 Word 撤销记录。</summary>
        Required,

        /// <summary>
        /// 不创建撤销记录的低层状态机能力；生产批插不使用，仅保留给独立状态机合同验证。
        /// </summary>
        NotRequired
    }

    /// <summary>
    /// 用户取消时的完成语义。两种模式不能共用一种语义：
    /// 普通模式的历史行为是「保留已完成的图片」，接续模式则要求整次可恢复。
    /// </summary>
    internal enum BatchInsertCancellationPolicy
    {
        /// <summary>普通模式：提交已成功的图片与必要的结构变化。</summary>
        PreserveCompleted,

        /// <summary>接续模式：取消即整次回滚到执行前。</summary>
        RollbackEntireOperation
    }

    /// <summary>
    /// 一次批量插图的操作级恢复会话（纯状态机）。
    ///
    /// 顺序固定为：TryBegin → 写入（RecordWrite）→ TryComplete。
    /// 失败时整次回滚；取消按 <see cref="BatchInsertCancellationPolicy"/> 决定提交或回滚；
    /// 成功时提交记录，用户仍可用一次 Ctrl+Z 撤销整次操作。
    ///
    /// 它直接实现 <see cref="IBatchInsertRecoveryScope"/>：运行生命周期需要的正是这套动作，
    /// 再包一层只会多出第二个「谁允许结束恢复边界」的定义点。
    /// </summary>
    internal sealed class BatchInsertRecoverySession : IBatchInsertRecoveryScope
    {
        /// <summary>撤销记录的基础显示名；COM 适配器会避开前一个同名记录。</summary>
        internal const string RecordName = "WordTools 批量插图";

        private readonly IOperationRecoveryContext _context;
        private readonly BatchInsertRecoveryMode _mode;
        private readonly BatchInsertCancellationPolicy _cancellationPolicy;
        private bool _started;
        private bool _finished;
        private bool _hasWrites;
        private bool _disposed;

        internal BatchInsertRecoverySession(IOperationRecoveryContext context, BatchInsertRecoveryMode mode)
            : this(context, mode, BatchInsertCancellationPolicy.RollbackEntireOperation)
        {
        }

        internal BatchInsertRecoverySession(
            IOperationRecoveryContext context,
            BatchInsertRecoveryMode mode,
            BatchInsertCancellationPolicy cancellationPolicy)
        {
            _context = context;
            _mode = mode;
            _cancellationPolicy = cancellationPolicy;
        }

        internal BatchInsertRecoveryMode Mode => _mode;

        internal BatchInsertCancellationPolicy CancellationPolicy => _cancellationPolicy;


        /// <summary>自定义撤销记录是否已成功开始。</summary>
        internal bool Started => _started;

        /// <summary>是否已经提交或回滚过。Dispose 不会重复结束记录。</summary>
        internal bool IsFinished => _finished;

        /// <summary>是否真的执行过整次回滚（Undo）。审计字段使用，提交路径恒为 false。</summary>
        public bool RollbackAttempted { get; private set; }

        /// <summary>整次回滚是否成功。</summary>
        public bool RollbackSucceeded { get; private set; }

        internal string LastError { get; private set; }

        internal bool TryBegin(out string error)
        {
            error = null;
            if (_finished || _disposed)
            {
                error = "恢复会话已结束，无法再次开始";
                return false;
            }

            if (_mode == BatchInsertRecoveryMode.NotRequired)
            {
                // 不创建 UndoRecord：旧路径保持零兼容性门槛。
                return true;
            }

            if (_context == null)
            {
                error = "恢复上下文不可用，无法开始撤销记录";
                return false;
            }

            _started = _context.TryBegin(out error);
            if (!_started)
            {
                LastError = error;
            }

            return _started;
        }

        /// <summary>标记即将调用文档写入 API；COM 适配器仍须确认实际撤销记录的归属。</summary>
        public void RecordWrite()
        {
            _hasWrites = true;
        }

        /// <summary>
        /// 结束本次会话。
        /// 失败（结构性/状态性）一律整次回滚；
        /// 用户取消按本会话的取消语义决定（普通模式保留已完成，接续模式整次回滚）；
        /// 其余情况提交。
        /// </summary>
        public bool TryComplete(bool cancelled, bool failed, out string error)
        {
            if (failed)
            {
                return TryRollback(out error);
            }

            if (cancelled && _cancellationPolicy == BatchInsertCancellationPolicy.RollbackEntireOperation)
            {
                return TryRollback(out error);
            }

            return TryCommit(out error);
        }

        internal bool TryCommit(out string error)
        {
            error = null;
            if (_finished)
            {
                return true;
            }

            _finished = true;
            if (!_started || _context == null)
            {
                _started = false;
                return true;
            }

            _started = false;
            if (_context.TryCommit(out error))
            {
                return true;
            }

            LastError = error;
            return false;
        }

        /// <summary>
        /// 整次回滚。只有自定义记录确实开始、且本次至少发生过一次写入时才调用 Undo，
        /// 否则会错误撤销用户此前的操作。
        /// </summary>
        internal bool TryRollback(out string error)
        {
            error = null;
            if (_finished)
            {
                return true;
            }

            _finished = true;

            if (!_started || _context == null)
            {
                _started = false;
                // NotRequired 或未开始记录：没有本次写入需要撤销。
                return true;
            }

            _started = false;

            if (!_hasWrites)
            {
                // 记录已开始但尚未写入：结束记录即可，不能 Undo。
                if (_context.TryCommit(out error))
                {
                    return true;
                }

                LastError = error;
                return false;
            }

            if (_context.TryRollback(out error))
            {
                RollbackAttempted = (_context as IOperationRecoveryObservation)?.RollbackAttempted ?? true;
                RollbackSucceeded = true;
                return true;
            }

            RollbackAttempted = (_context as IOperationRecoveryObservation)?.RollbackAttempted ?? true;
            RollbackSucceeded = false;

            // 回滚失败是发布阻断级错误，必须带上固定错误码供上层识别。
            error = "ROLLBACK_FAILED: " + error;
            LastError = error;
            return false;
        }

        /// <summary>
        /// 不重复结束记录：成功提交/回滚过则什么都不做；关闭失败时仅重试结束自有记录，不补做 Undo。
        /// 仍处于记录中则结束记录（保留已写入内容），避免把 Word 的 UndoRecord 留在打开状态。
        /// </summary>
        internal bool TryDispose(out string error)
        {
            error = null;
            if (_disposed)
            {
                return true;
            }

            _disposed = true;
            if (_finished)
            {
                if ((_context as IOperationRecoveryObservation)?.RecordStarted == true && !_context.TryCommit(out error))
                {
                    _disposed = false;
                    LastError = error;
                    return false;
                }
                return true;
            }

            if (TryCommit(out error)) return true;
            _disposed = false;
            return false;
        }

        public void Dispose()
        {
            TryDispose(out _);
        }
    }
}
