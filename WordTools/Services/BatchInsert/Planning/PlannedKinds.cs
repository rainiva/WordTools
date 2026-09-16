namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>计划中的一次表格结构变更类别。注意：不存在「增列」——程序不修改既有表格列数。</summary>
    internal enum PlannedTableMutationKind
    {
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
