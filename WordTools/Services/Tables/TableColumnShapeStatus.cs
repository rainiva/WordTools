namespace WordTools.Services.Tables
{
    /// <summary>
    /// 目标图片行列形的三态判定结果（发布阻断修复计划 Task 6.1 / 6.2）。
    ///
    /// 为什么必须是三态而不是布尔「是否匹配」：
    /// 混合宽度表、含横向合并标题的表、纵向合并或受保护对象都会让「这张表有几列」读不出来。
    /// 把「读不出来」并入「不匹配」会让用户看到「列数与设置不一致」这种误导性提示——
    /// 用户会去改「每行图片数」，而真正该做的是把光标放到普通、未合并的图片行。
    /// 因此 <see cref="Undetermined"/> 必须单独存在，并且和 <see cref="Mismatch"/> 一样在写入前终止。
    /// </summary>
    internal enum TableColumnShapeStatus
    {
        /// <summary>可信普通图片行的列数与「每行图片数」完全一致。</summary>
        ExactMatch,

        /// <summary>可信普通图片行可读，但列数与「每行图片数」不同。</summary>
        Mismatch,

        /// <summary>没有可信普通图片行，或它的列形无法可靠读出。</summary>
        Undetermined
    }
}
