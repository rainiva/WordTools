namespace WordTools.Services.Abstractions
{
    /// <summary>
    /// 操作级恢复边界抽象：把一次批量插图的多步写入合并成「一次提交」或「一次撤销」。
    ///
    /// 与 <see cref="IUndoRecordContext"/> 的区别：本接口额外提供整次回滚能力，
    /// 因此需要遵守更严格的约束——只有自定义记录确实开始、且本次至少发生过一次写入时，
    /// 才允许调用 Undo，避免误撤销用户此前的操作。
    /// </summary>
    public interface IOperationRecoveryContext
    {
        bool TryBegin(out string error);

        /// <summary>结束自定义记录并保留本次修改（仍然是一次 Ctrl+Z）。</summary>
        bool TryCommit(out string error);

        /// <summary>结束自定义记录并撤销本次修改，恢复执行前状态。</summary>
        bool TryRollback(out string error);
    }

    /// <summary>提供实际 Undo 调用的审计事实；空记录结束成功也可能没有执行 Undo。</summary>
    public interface IOperationRecoveryObservation
    {
        bool RollbackAttempted { get; }
        /// <summary>仍由当前适配器持有、尚未确认关闭的记录；收尾不能丢失此状态。</summary>
        bool RecordStarted { get; }
    }
}
