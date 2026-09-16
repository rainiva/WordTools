using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 一行允许被复制的格式属性快照。
    ///
    /// 只保存显式列出的属性：绝不复制文本、图片、域、书签、内容控件、批注、修订或嵌套表。
    /// 新插入的图片行/描述行以模板行的快照建立格式，避免继承相邻标题行的格式。
    /// </summary>
    internal sealed class TableRowFormatSnapshot
    {
        private TableRowFormatSnapshot(
            float rowHeight,
            WdRowHeightRule heightRule,
            float topPadding,
            float bottomPadding,
            float leftPadding,
            float rightPadding,
            WdParagraphAlignment paragraphAlignment,
            int shadingColor,
            bool captured)
        {
            RowHeight = rowHeight;
            HeightRule = heightRule;
            TopPadding = topPadding;
            BottomPadding = bottomPadding;
            LeftPadding = leftPadding;
            RightPadding = rightPadding;
            ParagraphAlignment = paragraphAlignment;
            ShadingColor = shadingColor;
            Captured = captured;
        }

        public float RowHeight { get; }

        public WdRowHeightRule HeightRule { get; }

        public float TopPadding { get; }

        public float BottomPadding { get; }

        public float LeftPadding { get; }

        public float RightPadding { get; }

        public WdParagraphAlignment ParagraphAlignment { get; }

        public int ShadingColor { get; }

        /// <summary>是否成功读取到格式。false 表示调用方必须拒绝自动插行。</summary>
        public bool Captured { get; }

        internal static TableRowFormatSnapshot NotCaptured()
        {
            return new TableRowFormatSnapshot(
                0f, WdRowHeightRule.wdRowHeightAuto, 0f, 0f, 0f, 0f,
                WdParagraphAlignment.wdAlignParagraphLeft, 0, false);
        }

        internal static TableRowFormatSnapshot Create(
            float rowHeight,
            WdRowHeightRule heightRule,
            float topPadding,
            float bottomPadding,
            float leftPadding,
            float rightPadding,
            WdParagraphAlignment paragraphAlignment,
            int shadingColor)
        {
            return new TableRowFormatSnapshot(
                rowHeight, heightRule, topPadding, bottomPadding, leftPadding, rightPadding,
                paragraphAlignment, shadingColor, true);
        }

        /// <summary>
        /// 缺少描述行时的默认描述行格式（发布阻断修复计划 Task 2.2）。
        ///
        /// 只复用图片行的边距与底纹；行高固定为自动、水平居中，
        /// 不复制标题、文本、域或受保护对象，因此不会把下游普通行的格式带进新描述行。
        /// 图片行模板未捕获时返回未捕获快照，调用方必须放弃插行并回滚。
        /// </summary>
        internal static TableRowFormatSnapshot CreateDefaultDescription(TableRowFormatSnapshot imageTemplate)
        {
            if (imageTemplate == null || !imageTemplate.Captured)
            {
                return NotCaptured();
            }

            return Create(
                0f,
                WdRowHeightRule.wdRowHeightAuto,
                imageTemplate.TopPadding,
                imageTemplate.BottomPadding,
                imageTemplate.LeftPadding,
                imageTemplate.RightPadding,
                WdParagraphAlignment.wdAlignParagraphCenter,
                imageTemplate.ShadingColor);
        }
    }
}
