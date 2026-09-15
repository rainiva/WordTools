using System;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 单个单元格的只读快照。缓存与计划都只使用该类型，保证候选扫描阶段不产生任何写入。
    /// </summary>
    internal sealed class TableCellSnapshot
    {
        public TableCellSnapshot(int rowIndex, int columnIndex, TableCellContentKind kind, string normalizedText)
        {
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            Kind = kind;
            NormalizedText = normalizedText ?? string.Empty;
        }

        public int RowIndex { get; }

        public int ColumnIndex { get; }

        public TableCellContentKind Kind { get; }

        /// <summary>去掉控制字符与首尾空白后的可见文本；仅用于分类与提示。</summary>
        public string NormalizedText { get; }

        public bool IsProtectedObject =>
            Kind == TableCellContentKind.ContentControl
            || Kind == TableCellContentKind.Bookmark
            || Kind == TableCellContentKind.Comment
            || Kind == TableCellContentKind.Revision
            || Kind == TableCellContentKind.NestedTable
            || Kind == TableCellContentKind.Merged
            || Kind == TableCellContentKind.Unreadable;

        public bool HasImage =>
            Kind == TableCellContentKind.InlineImage || Kind == TableCellContentKind.FloatingImage;

        /// <summary>接续模式允许替换的唯一非空类型：纯文本 N/A 占位。</summary>
        public bool IsPureNaPlaceholder => Kind == TableCellContentKind.PureNaPlaceholder;

        public override string ToString()
        {
            return string.Format("R{0}C{1}={2}", RowIndex, ColumnIndex, Kind);
        }
    }
}
