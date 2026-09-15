namespace WordTools.Services.Tables
{
    /// <summary>
    /// 单元格内容分类结果。
    /// 与旧的 <see cref="ImageCellAvailability"/> 不同，这里只描述「单元格里是什么」，
    /// 不表达「是否可以覆盖」——覆盖策略属于模式和计划的职责。
    /// </summary>
    internal enum TableCellContentKind
    {
        Empty,
        PureNaPlaceholder,
        InlineImage,
        FloatingImage,
        Text,
        Field,
        ContentControl,
        Bookmark,
        Comment,
        Revision,
        NestedTable,
        Merged,
        Unreadable
    }
}
