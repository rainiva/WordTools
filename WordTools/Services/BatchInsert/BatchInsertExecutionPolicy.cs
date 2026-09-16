namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 普通模式在写前必须采取的列动作。
    ///
    /// 语义固定（发布阻断修复计划 Task 0.2）：
    /// - 现有列数多于每行图片数 → 拒绝：绝不允许为了匹配参数而删除列（会连带删除图片、文字、域与未知对象）。
    /// - 列数一致 → 保持。
    /// - 列数不足 → 只有能力开启时才允许扩列，否则严格拒绝。
    /// </summary>
    internal enum BatchInsertColumnAction
    {
        Keep,
        Expand,
        RejectWouldDelete,
        RejectStrictMismatch
    }

    /// <summary>
    /// 批量插图的执行能力策略。这是构建/运行能力，不是用户设置：
    /// 不进入 UI、不写入注册表，用户无法绕过。
    ///
    /// 止血阶段生产默认值为 <c>false</c>（只允许拒绝），必须在完整计划、
    /// 风险确认与 Required 恢复接线完成后才允许在生产的同一次提交中改为 <c>true</c>。
    /// </summary>
    internal sealed class BatchInsertExecutionPolicy
    {
        internal BatchInsertExecutionPolicy(bool autoColumnExpansionEnabled)
        {
            AutoColumnExpansionEnabled = autoColumnExpansionEnabled;
        }

        internal bool AutoColumnExpansionEnabled { get; }

        internal BatchInsertColumnAction ResolveColumnAction(int actualColumnCount, int requestedColumnCount)
        {
            if (actualColumnCount > requestedColumnCount)
            {
                return BatchInsertColumnAction.RejectWouldDelete;
            }

            if (actualColumnCount == requestedColumnCount)
            {
                return BatchInsertColumnAction.Keep;
            }

            return AutoColumnExpansionEnabled
                ? BatchInsertColumnAction.Expand
                : BatchInsertColumnAction.RejectStrictMismatch;
        }
    }
}
