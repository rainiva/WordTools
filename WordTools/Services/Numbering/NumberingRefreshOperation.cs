namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 编号刷新的唯一操作词汇（V2 计划 Task 6 为 Task 7 预铺）。
    ///
    /// planner 的 <c>Operations</c> 投影只允许这五种操作；Task 7 的唯一执行器按此
    /// 序列落笔，取代 regex 快路径 / InlineShapes 慢路径的隐式行为。
    /// </summary>
    internal enum NumberingOperationKind
    {
        Clear,
        WriteText,
        WriteNative,
        Skip,
        Failure
    }

    /// <summary>
    /// 计划中的一个可执行/可跳过单元：目标行列 + 操作类型 + 编号值 + 决策理由。
    /// <see cref="Reason"/> 是契约的一部分（Skip/Clear/Failure 必须携带可读理由）。
    /// </summary>
    internal sealed class NumberingRefreshOperation
    {
        internal NumberingOperationKind Kind { get; set; }
        internal int RowIndex { get; set; }
        internal int ColumnIndex { get; set; }
        internal int? Number { get; set; }
        internal string Reason { get; set; }
    }
}
