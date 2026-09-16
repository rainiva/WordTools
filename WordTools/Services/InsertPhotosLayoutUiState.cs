using System;

namespace WordTools.Services
{
    /// <summary>
    /// 插图窗体的布局联动状态（纯逻辑，便于单元测试）。
    ///
    /// 规则：勾选接续后必须禁用「插入文件夹」并显示常驻行内提示。
    /// 接续会创建分组标题行，与「从当前行中间继续」在结构上冲突，
    /// 因此这里在 UI 层就表达出该约束，而不是等用户点下去才拒绝。
    /// </summary>
    public sealed class InsertPhotosLayoutUiState
    {
        /// <summary>每行图片数的默认值，与历史固定两列行为一致。</summary>
        public const int DefaultImagesPerRow = 2;

        /// <summary>
        /// 常驻行内提示文案；不做模态弹窗，避免打断批量操作。
        ///
        /// 勾选接续会在**同一次操作**里改变末格行为（不再自动补 N/A），因此必须在勾选处
        /// 立刻说清两件事：N/A 自动填充已停用，以及想保留占位就取消勾选。
        /// 这段文字不是仅靠颜色表达，屏幕阅读器可完整朗读（见无障碍契约测试）。
        /// </summary>
        public const string ContinueHintText =
            "请先确认光标位置\n" +
            "图片会从光标所在的空白格或 N/A 格开始。当前行放不下时，插件可能会在这里插入新行。" +
            "启用后，最后一个空单元格不会自动填写 N/A；如需保留占位，请先取消接续插图。" +
            "遇到合并单元格等复杂情况会停止，不会强行写入。中途取消会撤销本次接续。";

        private InsertPhotosLayoutUiState(bool continueFromCursor, int imagesPerRow)
        {
            ContinueFromCursor = continueFromCursor;
            ImagesPerRow = imagesPerRow;
        }

        public bool ContinueFromCursor { get; }

        /// <summary>已归一化到 1..4 的每行图片数。</summary>
        public int ImagesPerRow { get; }

        public bool InsertFolderEnabled => !ContinueFromCursor;

        public bool ContinueHintVisible => ContinueFromCursor;

        public static InsertPhotosLayoutUiState Create(bool continueFromCursor)
        {
            return new InsertPhotosLayoutUiState(continueFromCursor, DefaultImagesPerRow);
        }

        public static InsertPhotosLayoutUiState Create(bool continueFromCursor, int imagesPerRow)
        {
            return new InsertPhotosLayoutUiState(continueFromCursor, NormalizeImagesPerRow(imagesPerRow));
        }

        /// <summary>
        /// 缺失或非法配置一律回落到默认 2；请求边界的 fail-closed 校验仍然独立生效。
        /// </summary>
        public static int NormalizeImagesPerRow(int imagesPerRow)
        {
            return imagesPerRow >= 1 && imagesPerRow <= 4 ? imagesPerRow : DefaultImagesPerRow;
        }
    }
}
