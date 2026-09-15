using System;
using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    /// <summary>本次运行是否需要操作级恢复边界。</summary>
    internal enum BatchInsertRecoveryMode
    {
        /// <summary>接续模式，以及计划包含结构调整的普通模式。</summary>
        Required,

        /// <summary>
        /// 列数已匹配且无结构调整的普通模式。
        /// 保持既有「单文件失败后继续、取消保留已成功项」语义，不新增兼容性门槛。
        /// </summary>
        NotRequired
    }

    /// <summary>
    /// 一次批量插图的操作级恢复会话（纯状态机）。
    ///
    /// 顺序固定为：TryBegin → 写入（RecordWrite）→ TryComplete。
    /// 取消或异常时整次回滚；成功时提交记录，用户仍可用一次 Ctrl+Z 撤销整次操作。
    /// </summary>
    internal sealed class BatchInsertRecoverySession : IDisposable
    {
        /// <summary>固定记录名，与 Word 撤销列表中的显示一致。</summary>
        internal const string RecordName = "WordTools 批量插图";

        private readonly IOperationRecoveryContext _context;
        private readonly BatchInsertRecoveryMode _mode;
        private bool _started;
        private bool _finished;
        private bool _hasWrites;
        private bool _disposed;

        internal BatchInsertRecoverySession(IOperationRecoveryContext context, BatchInsertRecoveryMode mode)
        {
            _context = context;
            _mode = mode;
        }

        internal BatchInsertRecoveryMode Mode => _mode;

        /// <summary>自定义撤销记录是否已成功开始。</summary>
        internal bool Started => _started;

        /// <summary>本次是否至少发生过一次写入。</summary>
        internal bool HasWrites => _hasWrites;

        /// <summary>是否已经提交或回滚过。Dispose 不会重复结束记录。</summary>
        internal bool IsFinished => _finished;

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

        /// <summary>标记本次已经产生真实文档写入。只有在此之后才允许回滚。</summary>
        internal void RecordWrite()
        {
            _hasWrites = true;
        }

        /// <summary>
        /// 结束本次会话。取消与异常一律整次回滚；其余情况提交。
        /// </summary>
        internal bool TryComplete(bool cancelled, bool failed, out string error)
        {
            if (cancelled || failed)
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
                return true;
            }

            // 回滚失败是发布阻断级错误，必须带上固定错误码供上层识别。
            error = "ROLLBACK_FAILED: " + error;
            LastError = error;
            return false;
        }

        /// <summary>
        /// 不重复结束记录：已提交/回滚过则什么都不做；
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
                return true;
            }

            return TryCommit(out error);
        }

        public void Dispose()
        {
            TryDispose(out _);
        }
    }
}
