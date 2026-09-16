using WordTools.Services.Tables;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 写前必须采取的列动作。
    ///
    /// 语义固定（发布阻断修复计划 Phase 6）：程序只读判定列数，不修改既有表格结构。
    /// 2026-09-16 列数边界变更后，**不存在**「扩列」这一档：
    /// 列数不一致就是不一致，两个方向都必须拒绝。
    /// </summary>
    internal enum BatchInsertColumnAction
    {
        /// <summary>列形精确匹配，继续正常执行。</summary>
        Keep,

        /// <summary>可信普通行可读但列数不同：拒绝，且不提供「仍然继续」入口。</summary>
        RejectMismatch,

        /// <summary>列形无法可靠判定：拒绝，并引导用户把光标放到普通、未合并的图片行。</summary>
        RejectUndetermined
    }

    /// <summary>
    /// 批量插图的列形策略：把三态判定结果映射为「继续 / 拒绝」。
    ///
    /// 这里刻意没有任何能力开关：留一个「允许自动扩列」的布尔值，就等于在产品里
    /// 保留一条绕过列校验的入口（历史教训见计划 G2-09）。回退依赖 Git，而不是运行时开关。
    /// </summary>
    internal sealed class BatchInsertExecutionPolicy
    {
        internal BatchInsertColumnAction ResolveColumnAction(TableColumnShapeStatus status)
        {
            switch (status)
            {
                case TableColumnShapeStatus.ExactMatch:
                    return BatchInsertColumnAction.Keep;
                case TableColumnShapeStatus.Mismatch:
                    return BatchInsertColumnAction.RejectMismatch;
                default:
                    // Undetermined 与任何未来新增的未知态一律 fail-closed。
                    return BatchInsertColumnAction.RejectUndetermined;
            }
        }
    }
}
