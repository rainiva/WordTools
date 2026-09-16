namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 普通模式一次运行的故障分类（发布阻断修复计划 Task 1.3 Step 2）。
    ///
    /// 分类决定收尾语义，因此必须是显式值而不是散落在协调器里的 if：
    /// - <see cref="RecoverableFileFailure"/>：单文件失败，记录后继续，不触发整批回滚；
    /// - <see cref="FatalStructureOrStateFailure"/>：结构或状态失败，整次回滚并提示检查文档；
    /// - <see cref="None"/>：没有失败。
    /// </summary>
    internal enum BatchInsertFailureKind
    {
        None,

        RecoverableFileFailure,

        FatalStructureOrStateFailure
    }

    /// <summary>故障分类的纯映射。只有 fatal 才升级为整批回滚，单文件失败永远是 recoverable。</summary>
    internal static class BatchInsertFailureClassifier
    {
        internal static BatchInsertFailureKind Classify(bool executorFatal, int failedFileCount)
        {
            if (executorFatal)
            {
                return BatchInsertFailureKind.FatalStructureOrStateFailure;
            }

            return failedFileCount > 0
                ? BatchInsertFailureKind.RecoverableFileFailure
                : BatchInsertFailureKind.None;
        }
    }
}
