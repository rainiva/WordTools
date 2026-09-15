namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>计划中的一次表格结构变更类别。</summary>
    internal enum PlannedTableMutationKind
    {
        /// <summary>增加列是唯一允许的自动列变更；计划中永不出现删除列。</summary>
        AddColumns,
        FixColumnWidth,
        ClearNumbering,
        PreAllocateRows,
        CreateTitleRow
    }

    /// <summary>计划中插入的行类型。</summary>
    internal enum PlannedRowKind
    {
        TitleRow,
        ImageRow,
        DescriptionRow
    }

    /// <summary>计划中的一次单元格内容写入类别。</summary>
    internal enum PlannedCellWriteKind
    {
        Description,
        Numbering,
        NaPlaceholder
    }
}
