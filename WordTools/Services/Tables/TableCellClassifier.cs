using System;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 单元格的原始只读信号。分类器只消费这些布尔与文本，不做任何 COM 访问，
    /// 因此可以在单元测试中完整枚举优先级矩阵。
    /// </summary>
    internal sealed class TableCellSignals
    {
        public TableCellSignals(
            string normalizedText,
            bool hasInlineImage,
            bool hasFloatingImage,
            bool hasSeqField,
            bool hasOtherField,
            bool hasContentControl,
            bool hasBookmark,
            bool hasComment,
            bool hasRevision,
            bool hasNestedTable,
            bool isMerged,
            bool isUnreadable)
        {
            NormalizedText = normalizedText ?? string.Empty;
            HasInlineImage = hasInlineImage;
            HasFloatingImage = hasFloatingImage;
            HasSeqField = hasSeqField;
            HasOtherField = hasOtherField;
            HasContentControl = hasContentControl;
            HasBookmark = hasBookmark;
            HasComment = hasComment;
            HasRevision = hasRevision;
            HasNestedTable = hasNestedTable;
            IsMerged = isMerged;
            IsUnreadable = isUnreadable;
        }

        public string NormalizedText { get; }

        public bool HasInlineImage { get; }

        public bool HasFloatingImage { get; }

        public bool HasSeqField { get; }

        public bool HasOtherField { get; }

        public bool HasContentControl { get; }

        public bool HasBookmark { get; }

        public bool HasComment { get; }

        public bool HasRevision { get; }

        public bool HasNestedTable { get; }

        public bool IsMerged { get; }

        public bool IsUnreadable { get; }
    }

    /// <summary>
    /// 单元格分类纯函数。
    /// 优先级固定为：不可读 &gt; 合并 &gt; 受保护对象（嵌套表/内容控件/批注/修订/书签）
    /// &gt; 图片 &gt; 字段 &gt; 文本/纯 N/A 占位 &gt; 空白。
    /// 「受保护对象优先」保证视觉上像空白的格子不会被当作空白格覆盖。
    /// </summary>
    internal static class TableCellClassifier
    {
        internal const string NaPlaceholderText = "N/A";

        internal static TableCellContentKind Classify(TableCellSignals signals)
        {
            if (signals == null || signals.IsUnreadable)
            {
                return TableCellContentKind.Unreadable;
            }

            if (signals.IsMerged)
            {
                return TableCellContentKind.Merged;
            }

            if (signals.HasNestedTable)
            {
                return TableCellContentKind.NestedTable;
            }

            if (signals.HasContentControl)
            {
                return TableCellContentKind.ContentControl;
            }

            if (signals.HasComment)
            {
                return TableCellContentKind.Comment;
            }

            if (signals.HasRevision)
            {
                return TableCellContentKind.Revision;
            }

            if (signals.HasBookmark)
            {
                return TableCellContentKind.Bookmark;
            }

            if (signals.HasInlineImage)
            {
                return TableCellContentKind.InlineImage;
            }

            if (signals.HasFloatingImage)
            {
                return TableCellContentKind.FloatingImage;
            }

            if (signals.HasSeqField || signals.HasOtherField)
            {
                return TableCellContentKind.Field;
            }

            string text = (signals.NormalizedText ?? string.Empty).Trim();
            if (text.Length == 0)
            {
                return TableCellContentKind.Empty;
            }

            // 严格区分大小写：小写 n/a 是用户自己的文本，不能当作可替换占位。
            return string.Equals(text, NaPlaceholderText, StringComparison.Ordinal)
                ? TableCellContentKind.PureNaPlaceholder
                : TableCellContentKind.Text;
        }

        /// <summary>
        /// 是否为「纯文本 N/A 占位」：去除首尾空白后严格等于 N/A，大小写敏感。
        /// </summary>
        internal static bool IsPureNaPlaceholder(string text)
        {
            return string.Equals((text ?? string.Empty).Trim(), NaPlaceholderText, StringComparison.Ordinal);
        }
    }
}
